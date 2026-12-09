# turboxlsx

**简体中文** | [English](https://github.com/GreyRaphael/turboxlsx/blob/main/README-en.md)

基于 Rust 打造的高性能 Python 3.12+ `.xlsx` 读写库（`pyo3` `abi3-py312`、`rawzip`、`flate2/zlib-rs`、`rayon` 与 SIMD 字节流 XML 解析），专注纯数据场景的极致读写吞吐与低内存占用。

## 核心特性

- **超高速写入**：列式 SoA 紧凑存储、`PyBuffer` 零拷贝支持（`numpy.ndarray`、`array.array`、`memoryview`）、零堆分配手写 XML 生成（`itoa` + `zmij`）、恒定 `O(1)` 内存流式行写入，以及基于 `rayon` + `zlib-rs` SIMD 的多 Sheet 并行压缩。
- **超高速读取**：惰性秒开元信息（< 1 ms）、按需加载单表、流式行区间早停（`start_row`/`end_row` 读满即停解压）、列投影过滤、共享字符串 `PyUnicode` 复用缓存，支持 `dates=True/False` 自动识别 Excel 日期。
- **简洁易用的 API**：提供一行式 `read()` / `write()` 快捷函数，以及支持上下文管理器的 `open()` / `Writer()` 流式与多 Sheet 接口，附带完整 `.pyi` 类型提示。
- **全平台纯 Rust**：零 C 编译器依赖，单个 `abi3-py312` wheel 覆盖 Linux / macOS / Windows（Python 3.12+）。

## 快速开始

### 一行读写

```python
import turboxlsx as tx

# 写入行数据或列字典（自动识别 list、numpy.ndarray、array.array）
tx.write("out.xlsx", [[1, "alice", 99.5], [2, "bob", 120.0]], headers=["id", "name", "score"])
tx.write("cols.xlsx", {"id": [1, 2, 3], "val": [1.5, 2.5, 3.5]})

# 读取为行列表、列字典，或按行列裁剪读取
rows = tx.read("out.xlsx")
cols = tx.read("out.xlsx", as_columns=True, header=True)
part = tx.read("out.xlsx", start_row=1, end_row=100, columns=[0, 2], dates=True)
```

### 多 Sheet、流式读写与内存字节流

```python
import turboxlsx as tx

# 写入多 Sheet（每个 Sheet 独立选择列式批量模式或流式行写模式）
with tx.Writer("report.xlsx", compression_level=1) as wb:
    ws1 = wb.add_sheet("Metrics", headers=["id", "value"])
    ws1.write_columns([[1, 2, 3], [10.5, 20.5, 30.5]])

    ws2 = wb.add_sheet("Logs", headers=["ts", "msg"])
    ws2.write_rows([[1, "started"], [2, "done"]])

# 直接导出到内存 bytes（同样支持从 bytes / memoryview 读取）
raw_bytes = tx.write(None, [[1, "a"], [2, "b"]])

# 恒定内存流式分批读取大文件
with tx.open("report.xlsx") as wb:
    print(wb.sheet_names)
    for batch in wb["Logs"].iter_rows(batch_size=4096):
        ...
```

### 行为说明

- **写入**：为追求纯数据极致吞吐，写入侧不生成单元格样式格式；`NaN` / `Inf` 默认写为空单元格（可通过 `nan_policy="error"` 改为报错）；传入 `datetime.date` / `datetime.datetime` 时自动格式化为 ISO-8601 字符串。
- **读取**：数字单元格自动区分 `int` 与 `float`；公式单元格返回缓存计算值；错误单元格（如 `#DIV/0!`、`#N/A`）返回错误字符串；默认开启 `dates=True` 自动转换 Excel 日期。

## 性能基准测试

测试环境：**AMD Ryzen 7 255（8 vCPU, Linux）**，**Python 3.13.5**（`turboxlsx 2.0.0`、`fastexcel 0.22.0`、`python-calamine 0.10.0`、`xlsxwriter 3.3.5`、`openpyxl 3.1.5`、`LibXL 5.3.0` 纯 C `-O3` 基线）。运行 `python examples/bench.py` 可复现 Python 对照测试。

### 写入性能

| 测试场景 | 库 / 模式 | 耗时 | 吞吐量 | 相对加速比 |
|---|---|---:|---:|---:|
| **多 Sheet 数值写**<br>（196.6 万格：65,535×10 + 65,535×20） | **`turboxlsx`（NumPy 列式并行）** | **0.081 s** | **24.30 M cells/s** | 快于 xlsxwriter **49x** / LibXL C **31x** |
| | **`turboxlsx`（PyList 列式并行）** | **0.099 s** | **19.76 M cells/s** | 快于 xlsxwriter **40x** |
| | **`turboxlsx`（流式 `write_rows`）** | **0.139 s** | **14.16 M cells/s** | 快于 xlsxwriter **29x** |
| | `LibXL 5.3.0`（纯 C，无 Python 开销） | 2.560 s | 0.77 M cells/s | 1.6x |
| | `xlsxwriter`（`constant_memory=True`） | 3.972 s | 0.49 M cells/s | 1.0x |
| **混合数据写**<br>（100 万格：100k×10，含 int/float/str/bool/None） | **`turboxlsx`（`inlineStr`, `level=1`）** | **0.072 s** | **13.96 M cells/s** | 快于 LibXL C **22x** |
| | **`turboxlsx`（`shared_strings=True`, `level=1`）** | **0.097 s** | **10.36 M cells/s** | 快于 LibXL C **16x** |
| | `LibXL 5.3.0`（纯 C，无 Python 开销） | 1.571 s | 0.64 M cells/s | 1.0x |

### 读取性能

| 测试场景 | 库 / 模式 | 耗时 | 吞吐量 | 相对速度 |
|---|---|---:|---:|---:|
| **多 Sheet 数值全量读**<br>（196.6 万格） | **`turboxlsx`（`read_rows`）** | **0.228 s** | **8.62 M cells/s** | **1.0x（最快）** |
| | `fastexcel`（`to_arrow`，零 Python 装箱） | 0.458 s | 4.30 M cells/s | 慢 2.0x |
| | `fastexcel`（`to_arrow -> to_pydict`） | 0.479 s | 4.10 M cells/s | 慢 2.1x |
| | `python-calamine`（`to_python`） | 0.800 s | 2.46 M cells/s | 慢 3.5x |
| | `LibXL 5.3.0`（纯 C，无 Python 开销） | 3.692 s | 0.53 M cells/s | 慢 16.2x |
| **混合数据全量读（SST）**<br>（100 万格：100k×10） | **`turboxlsx`（`read_columns`）** | **0.110 s** | **9.07 M cells/s** | **1.0x（最快）** |
| | **`turboxlsx`（`read_rows`）** | **0.120 s** | **8.30 M cells/s** | 慢 1.09x |
| | `fastexcel`（`to_arrow`） | 0.278 s | 3.60 M cells/s | 慢 2.5x |
| | `fastexcel`（`to_arrow -> to_pydict`） | 0.299 s | 3.35 M cells/s | 慢 2.7x |
| | `python-calamine`（`to_python`） | 0.458 s | 2.18 M cells/s | 慢 4.2x |
| | `LibXL 5.3.0`（纯 C，无 Python 开销） | 2.462 s | 0.41 M cells/s | 慢 22.4x |
| | `openpyxl`（`read_only=True`） | 3.227 s | 0.31 M cells/s | 慢 29.3x |
| **部分行 + 列投影读取**<br>（100k×10 中取前 1,000 行 × 2 列） | **`turboxlsx`（流式早停 + 列投影）** | **6.31 ms** | — | **1.0x（最快）** |
| | `fastexcel`（`n_rows=999, use_columns`） | 245.82 ms | — | **慢 39x** |
| | `LibXL 5.3.0`（`xlBookLoadPartiallyA`，纯 C） | 1105.95 ms | — | **慢 175x** |

> 说明：`turboxlsx` 专注纯数据 `.xlsx` 高速读写（写入侧不含样式格式）；若需要复杂单元格样式、公式编写、旧版 `.xls` 格式或原地编辑已有工作簿，可搭配 `openpyxl` / `xlsxwriter` / `LibXL` 等库使用。

## 本地开发

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install maturin pytest openpyxl xlsxwriter numpy
maturin develop --release
pytest
```
