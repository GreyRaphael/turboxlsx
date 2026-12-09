# turboxlsx

**简体中文** | [English](https://github.com/GreyRaphael/turboxlsx/blob/main/README-en.md)

基于 Rust 打造的高性能 Python 3.12+ `.xlsx` 读写库（`pyo3` `abi3-py312`、`rawzip`、`flate2/zlib-rs`、`rayon`、SIMD 字节流 XML 解析与零依赖 Arrow C Data Interface），专注纯数据场景的极致读写吞吐与低内存占用。

## 核心特性

- **超高速写入**：列式 SoA 紧凑存储、`PyBuffer` 一维/二维零拷贝直写（`numpy.ndarray`、`array.array`、`memoryview`）、Arrow C Stream / Polars / PyArrow / Pandas DataFrame 直接写入、零堆分配 XML 生成（`itoa` + `zmij`）、恒定 `O(1)` 内存流式行写、多 Sheet `rayon` + `zlib-rs` 并行压缩。
- **零开销实用写选项**：支持 `freeze_panes`（冻结窗格）、`auto_filter`（自动筛选）、`col_widths`（列宽）、`hidden`（隐藏表）、`tab_color`（标签色）及可选 `native_dates=True`（静态预置原生 Excel 日期序列号，零样式表开销）。
- **超高速读取**：惰性秒开元信息（< 1 ms，支持 `sheet_states`、`defined_names`、`ws.shape`、`ws.headers`）、流式早停（`start_row`/`end_row`）、按列名或下标投影（`columns=["c0", "c2"]`）、多 Sheet `rayon` 并行读（`read_all` / `read(sheet=None)`）、合并单元格解析与自动填充（`merged_cells` / `fill_merged=True`）、共享字符串 `PyUnicode` 复用缓存。
- **零依赖 Arrow 零拷贝导出**：内置 Arrow PyCapsule 协议（`__arrow_c_stream__`），无需安装 `pyarrow` 作为依赖即可通过 `read_arrow()` 零装箱直通 PyArrow / Polars / DuckDB。
- **全平台纯 Rust**：零 C 编译器依赖，单个 `abi3-py312` wheel 覆盖 Linux（x86_64 / aarch64）、macOS（Apple Silicon）、Windows（x64）。

## 快速开始

### 一行读写与 Arrow / DataFrame 互操作

```python
import turboxlsx as tx

# 写入行数据、列字典、2D NumPy 矩阵或 DataFrame（Polars / PyArrow / Pandas）
tx.write("out.xlsx", [[1, "alice", 99.5], [2, "bob", 120.0]], headers=["id", "name", "score"])
tx.write("cols.xlsx", {"id": [1, 2, 3], "val": [1.5, 2.5, 3.5]}, freeze_panes=(1, 0), auto_filter=True)

# 读取为行列表、列字典、全表并行读或按列名裁剪早停读
rows = tx.read("out.xlsx")
cols = tx.read("out.xlsx", as_columns=True, header=True)
all_sheets = tx.read("out.xlsx", sheet=None)  # 多 Sheet 并行读
part = tx.read("out.xlsx", start_row=0, end_row=100, columns=["id", "score"], dates=True)

# 零拷贝导出到 PyArrow / Polars（不引入 pyarrow 依赖）
import pyarrow as pa
tbl = pa.table(tx.read_arrow("out.xlsx"))
```

### 多 Sheet、流式读写、合并单元格与内存字节流

```python
import datetime as dt
import turboxlsx as tx

# 写入多 Sheet（每个 Sheet 独立选择列式批量模式或流式行写模式）
with tx.Writer("report.xlsx", compression_level=1, native_dates=True) as wb:
    ws1 = wb.add_sheet(
        "Metrics",
        headers=["day", "id", "value"],
        freeze_panes=(1, 0),
        auto_filter=True,
        col_widths=[14.0, 10.0, 12.0],
        tab_color="#1F4E78",
    )
    ws1.write_columns([[dt.date(2026, 12, 10)], [1], [10.5]])

    ws2 = wb.add_sheet("Logs", headers=["ts", "msg"], hidden=True)
    ws2.write_rows([[1, "started"], [2, "done"]])

# 直接导出到内存 bytes（同样支持从 bytes / memoryview 读取）
raw_bytes = tx.write(None, [[1, "a"], [2, "b"]])

# 秒级元信息探测、合并单元格填充与恒定内存流式迭代
with tx.open("report.xlsx") as wb:
    print(wb.sheet_names, wb.sheet_states, wb.defined_names)
    ws = wb["Metrics"]
    print(ws.shape, ws.headers, ws.merged_cells)
    rows = ws.read_rows(fill_merged=True)
    for batch in wb["Logs"].iter_rows(batch_size=4096):
        ...
```

### 行为说明

- **写入**：默认不写单元格样式以追求极致吞吐；`NaN` / `Inf` 默认写为空单元格（可配 `nan_policy="error"`）；`datetime.date` / `datetime.datetime` 默认转 ISO-8601 字符串，开启 `native_dates=True` 时写为原生 Excel 日期序列号（静态预置 `yyyy-mm-dd` 与 `yyyy-mm-dd hh:mm:ss`）。
- **读取**：数字单元格自动区分 `int` 与 `float`；公式单元格返回缓存计算值；错误单元格（如 `#DIV/0!`、`#N/A`）返回错误字符串；默认 `dates=True` 自动识别 Excel 日期，`fill_merged=False` 保持零额外开销。

## 性能基准测试

测试环境：**AMD Ryzen 7 255（8 vCPU, Linux）**，**Python 3.13.5**（`turboxlsx 2.1.0`、`fastexcel 0.22.0`、`python-calamine 0.10.0`、`xlsxwriter 3.3.5`、`openpyxl 3.1.5`、`LibXL 5.3.0` 纯 C `-O3` 基线）。运行 `python examples/bench.py` 可复现 Python 对照测试。

### 写入性能

| 测试场景 | 库 / 模式 | 耗时 | 吞吐量 | 相对加速比 |
|---|---|---:|---:|---:|
| **多 Sheet 数值写**<br>（196.6 万格：65,535×10 + 65,535×20） | **`turboxlsx`（Arrow Table 并行）** | **0.086 s** | **22.77 M cells/s** | 快于 xlsxwriter **50x** / LibXL C **30x** |
| | **`turboxlsx`（NumPy 列式并行）** | **0.092 s** | **21.34 M cells/s** | 快于 xlsxwriter **47x** |
| | **`turboxlsx`（PyList 列式并行）** | **0.101 s** | **19.50 M cells/s** | 快于 xlsxwriter **43x** |
| | **`turboxlsx`（2D NumPy 流式直写）** | **0.115 s** | **17.12 M cells/s** | 快于 xlsxwriter **38x** |
| | **`turboxlsx`（流式 `write_rows`）** | **0.140 s** | **14.09 M cells/s** | 快于 xlsxwriter **31x** |
| | `LibXL 5.3.0`（纯 C，无 Python 开销） | 2.560 s | 0.77 M cells/s | 1.7x |
| | `xlsxwriter`（`constant_memory=True`） | 4.336 s | 0.45 M cells/s | 1.0x |
| **混合数据写**<br>（100 万格：100k×10，含 int/float/str/bool/None） | **`turboxlsx`（`inlineStr`, `level=1`）** | **0.069 s** | **14.41 M cells/s** | 快于 LibXL C **23x** |
| | **`turboxlsx`（`shared_strings=True`, `level=1`）** | **0.092 s** | **10.90 M cells/s** | 快于 LibXL C **17x** |
| | `LibXL 5.3.0`（纯 C，无 Python 开销） | 1.571 s | 0.64 M cells/s | 1.0x |

### 读取性能

| 测试场景 | 库 / 模式 | 耗时 | 吞吐量 | 相对速度 |
|---|---|---:|---:|---:|
| **多 Sheet 数值全量读**<br>（196.6 万格） | **`turboxlsx`（`read_arrow` → PyArrow）** | **0.178 s** | **11.07 M cells/s** | **1.0x（最快）** |
| | **`turboxlsx`（`read_all` 多核并行）** | **0.192 s** | **10.23 M cells/s** | 慢 1.08x |
| | **`turboxlsx`（`read_rows` 顺序）** | **0.240 s** | **8.18 M cells/s** | 慢 1.35x |
| | `fastexcel`（`to_arrow`，零 Python 装箱） | 0.460 s | 4.28 M cells/s | **慢 2.6x** |
| | `fastexcel`（`to_arrow -> to_pydict`） | 0.494 s | 3.98 M cells/s | **慢 2.8x** |
| | `python-calamine`（`to_python`） | 0.810 s | 2.43 M cells/s | **慢 4.6x** |
| | `LibXL 5.3.0`（纯 C，无 Python 开销） | 3.692 s | 0.53 M cells/s | **慢 20.7x** |
| **混合数据全量读（SST）**<br>（100 万格：100k×10） | **`turboxlsx`（`read_arrow` → PyArrow）** | **0.088 s** | **11.34 M cells/s** | **1.0x（最快）** |
| | **`turboxlsx`（`read_columns`）** | **0.102 s** | **9.85 M cells/s** | 慢 1.16x |
| | **`turboxlsx`（`read_rows`）** | **0.116 s** | **8.64 M cells/s** | 慢 1.32x |
| | `fastexcel`（`to_arrow`） | 0.266 s | 3.75 M cells/s | **慢 3.0x** |
| | `fastexcel`（`to_arrow -> to_pydict`） | 0.290 s | 3.45 M cells/s | **慢 3.3x** |
| | `python-calamine`（`to_python`） | 0.484 s | 2.07 M cells/s | **慢 5.5x** |
| | `openpyxl`（`read_only=True`） | 2.322 s | 0.43 M cells/s | **慢 26.4x** |
| | `LibXL 5.3.0`（纯 C，无 Python 开销） | 2.462 s | 0.41 M cells/s | **慢 28.0x** |
| **按列名投影 + 早停部分读**<br>（100k×10 取前 1,000 行 × `["c0", "c2"]`） | **`turboxlsx`（`read_arrow` 早停）** | **6.14 ms** | — | **1.0x（最快）** |
| | **`turboxlsx`（`read` 早停）** | **6.38 ms** | — | 慢 1.04x |
| | `fastexcel`（`n_rows=999, use_columns`） | 251.25 ms | — | **慢 41x** |
| | `LibXL 5.3.0`（`xlBookLoadPartiallyA`，纯 C） | 1105.95 ms | — | **慢 180x** |

> 说明：`turboxlsx` 专注纯数据 `.xlsx` 高速读写（写入侧不含复杂单元格样式）；若需要精细字体/边框样式、公式编辑、旧版 `.xls` 格式或原地编辑已有工作簿，可搭配 `openpyxl` / `xlsxwriter` / `LibXL` 使用。

## 本地开发

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install maturin pytest openpyxl xlsxwriter numpy pyarrow
maturin develop --release
pytest
```
