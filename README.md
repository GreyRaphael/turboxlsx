# turboxlsx

**简体中文** | [English](https://github.com/GreyRaphael/turboxlsx/blob/main/README-en.md) | [Rust Crate (`cargo add turboxlsx`)](https://github.com/GreyRaphael/turboxlsx/blob/main/README-rust.md)

基于 Rust 打造的高性能 Python 3.12+ `.xlsx` 读写库（`pyo3` `abi3-py312`、`rawzip`、`flate2/zlib-rs`、`rayon`、SIMD 字节流 XML 解析与零依赖 Arrow C Data Interface），专注纯数据场景的极致读写吞吐与低内存占用。

## 核心特性

- **超高速写入**：列式 SoA 紧凑存储、`PyBuffer` 一维/二维零拷贝直写（`numpy.ndarray`、`array.array`、`memoryview`）、Arrow C Stream / Polars / PyArrow / Pandas DataFrame 直接写入、零堆分配 XML 生成（`itoa` + `zmij`）、恒定 `O(1)` 内存流式行写、多 Sheet `rayon` + `zlib-rs` 并行压缩。
- **零开销实用写选项**：支持 `freeze_panes`（冻结窗格）、`auto_filter`（自动筛选）、`col_widths`（列宽）、`hidden`（隐藏表）、`tab_color`（标签色）及可选 `native_dates=True`（静态预置原生 Excel 日期序列号，零样式表开销）。
- **超高速读取**：惰性秒开元信息（< 1 ms，支持 `sheet_states`、`defined_names`、`ws.shape`、`ws.headers`）、流式早停（`start_row`/`end_row`）、按列名或下标投影（`columns=["c0", "c2"]`）、多 Sheet `rayon` 并行读（`read_all` / `read(sheet=None)`）、合并单元格解析与自动填充（`merged_cells` / `fill_merged=True`）、共享字符串 `PyUnicode` 复用缓存。
- **零依赖 Arrow 零拷贝导出**：内置 Arrow PyCapsule 协议（`__arrow_c_stream__`），无需安装 `pyarrow` 作为依赖即可通过 `read_arrow()` 零装箱直通 PyArrow / Polars / DuckDB。
- **全平台纯 Rust**：零 C 编译器依赖，单个 `abi3-py312` wheel 覆盖 Linux（x86_64 / aarch64）、macOS（Apple Silicon）、Windows（x64）。

## API 参数与用法详解

### 1. 读取：`read()` / `read_arrow()` / `open()`

#### `tx.read(source, sheet=0, *, ...)` 参数说明

| 参数 | 类型 | 默认值 | 说明 |
|---|---|---|---|
| `source` | `str \| PathLike \| bytes \| bytearray \| memoryview` | 必填 | `.xlsx` 文件路径或内存字节数据 |
| `sheet` | `int \| str \| None` | `0` | 指定工作表下标（支持负数如 `-1`）或名称；传 **`None`** 时多核并行读取**全部工作表**并返回 `dict[sheet_name, ...]` |
| `header` | `bool` | `True` | 在 `as_columns=True`（或 `read_arrow`）时，是否将首行作为列名键；`False` 时自动命名为 `col_0`, `col_1`, ... |
| `start_row` | `int` | `0` | 起始行号（0-based，包含）；跳过前面的行不分配内存 |
| `end_row` | `int \| None` | `None` | 结束行号（0-based，不包含）；达到后**立刻中止 Deflate 流解压**（早停优化） |
| `columns` | `Sequence[int \| str] \| None` | `None` | 列投影过滤，支持 0-based 下标、表头列名或混用（如 `[0, "amount"]`），未选中列直接跳过 XML 解析 |
| `skip_empty` | `bool` | `False` | 是否跳过全空行 / 仅含样式的空白行 |
| `as_columns` | `bool` | `False` | `False` 返回 `list[list[Any]]`；`True` 返回列字典 `dict[str, list[Any]]` |
| `dates` | `bool` | `True` | `True` 时依据 `styles.xml` 自动将 Excel 日期转为 `datetime.date` / `datetime.datetime`；`False` 返回原始数值序列号 |
| `fill_merged` | `bool` | `False` | `True` 时在单遍流中解析 `<mergeCells>`，将合并区域左上角的值自动填充到区域内所有空白格 |

> `tx.read_arrow(source, sheet=0, *, header=True, start_row=0, end_row=None, columns=None, skip_empty=False, dates=True, fill_merged=False)` 参数含义完全一致，返回支持 `__arrow_c_stream__` 的 `ArrowTable` 对象，零拷贝直通 PyArrow / Polars / DuckDB。

#### 读取用法示例

```python
import turboxlsx as tx

# 1) 基础读取 & 列式读取
rows = tx.read("sales.xlsx")                                        # 第 1 个 sheet -> list[list[Any]]
cols = tx.read("sales.xlsx", sheet="Orders", as_columns=True)       # -> {"id": [...], "amount": [...]}

# 2) 按行列裁剪早停读（百 MB 文件取前 1000 行仅需几毫秒）
part = tx.read("big.xlsx", start_row=0, end_row=1000, columns=["id", "city"])
part_by_idx = tx.read("big.xlsx", start_row=100, end_row=200, columns=[0, 2, 5], skip_empty=True)

# 3) 读取合并单元格报表 & 控制日期解析
filled = tx.read("report.xlsx", fill_merged=True)                   # 合并单元格自动填充
raw_serials = tx.read("report.xlsx", dates=False)                   # 保留原始 Excel 日期序列号

# 4) 多 Sheet 并行读取
all_sheets = tx.read("multi.xlsx", sheet=None, as_columns=True)     # -> {"Sheet1": {...}, "Sheet2": {...}}

# 5) 零拷贝读取到 Arrow / Polars（不强依赖 pyarrow）
import pyarrow as pa
tbl = pa.table(tx.read_arrow("big.xlsx", columns=["id", "amount"]))
# 或 Polars: df = polars.from_arrow(tx.read_arrow("big.xlsx"))

# 6) 使用 open() 探测元信息 + 恒定内存流式分批读
with tx.open("big.xlsx") as wb:
    print(wb.sheet_names)      # ['Orders', 'Logs']（秒开，不解压 sheet）
    print(wb.sheet_states)     # {'Orders': 'visible', 'Logs': 'hidden'}
    print(wb.defined_names)    # {'TaxRate': 'Orders!$C$2'}

    ws = wb["Orders"]
    print(ws.shape)            # (100001, 10)（读 <dimension> 估算，不扫描全文）
    print(ws.headers)          # ['id', 'city', 'amount', ...]（仅读第 1 行）
    print(ws.merged_cells)     # [(1, 0, 3, 0), ...]（0-based 闭区间）

    # 选定多个 Sheet 并行读取
    subset = wb.read_all(sheets=["Orders", -1], as_columns=True)

    # 恒定内存流式分批迭代（batch_size 默认 4096）
    for batch in ws.iter_rows(batch_size=4096, columns=["id", "amount"]):
        process(batch)
```

---

### 2. 写入：`write()` / `Writer()` / `add_sheet()`

#### `tx.write(target, data, *, ...)` 与 `Writer` / `add_sheet` 参数说明

| 参数 | 位置 | 类型 | 默认值 | 说明 |
|---|---|---|---|---|
| `target` / `path` | `write` / `Writer` | `str \| PathLike \| None` | 必填 / `None` | 输出 `.xlsx` 路径；`tx.write(None, ...)` 直接返回内存 `bytes` |
| `data` | `write` | 行列表 / 列字典 / 多 Sheet 字典 / 2D NumPy / DataFrame | 必填 | 自动识别行数据、列字典、多表字典、2D `ndarray`、PyArrow/Polars（`__arrow_c_stream__`）与 Pandas DataFrame |
| `sheet` | `write` | `str` | `"Sheet1"` | 单表写入时的 Sheet 名（多表字典时使用字典键） |
| `headers` | `write` / `add_sheet` | `Sequence[str] \| None` | `None` | 首行表头；写入列字典或 DataFrame 时自动使用列名 |
| `compression_level` | `write` / `Writer` | `int` (`0..=9`) | `1` | Deflate 压缩级别：`0` 不压缩极速、`1` 速度/体积最佳甜点、`6..9` 更高压缩率 |
| `shared_strings` | `write` / `Writer` | `bool` | `False` | `False` 使用 `inlineStr`（最快、支持多核并行）；`True` 使用 `sharedStrings.xml`（低基数重复文本体积更小） |
| `native_dates` | `write` / `Writer` | `bool` | `False` | `False` 将 `date`/`datetime` 转为 ISO-8601 字符串；`True` 写为原生 Excel 日期序列号（内置 `yyyy-mm-dd` / `yyyy-mm-dd hh:mm:ss`） |
| `nan_policy` | `write` / `Writer` | `"empty" \| "error"` | `"empty"` | 遇到 `NaN`/`Inf` 时的策略：`"empty"` 写为空格（默认），`"error"` 抛出 `ValueError` |
| `freeze_panes` | `write` / `add_sheet` | `tuple[int, int] \| None` | `None` | 冻结窗格 `(rows, cols)`：`(1, 0)` 冻结首行、`(0, 1)` 冻结首列、`(1, 2)` 冻结前 1 行 + 前 2 列 |
| `auto_filter` | `write` / `add_sheet` | `bool` | `False` | 是否在整张数据区域开启 Excel 自动筛选下拉箭头 |
| `col_widths` | `write` / `add_sheet` | `Sequence[float \| None] \| Mapping[int, float] \| None` | `None` | 手动设置列宽（按顺序列表如 `[15, None, 25]` 或下标字典如 `{0: 15, 2: 25}`），零热路径开销 |
| `hidden` | `add_sheet` | `bool` | `False` | 是否隐藏该工作表 |
| `tab_color` | `add_sheet` | `str \| None` | `None` | 工作表标签颜色，支持 `"#RRGGBB"` / `"RRGGBB"` / `"AARRGGBB"`（如 `"#1F4E78"`） |

#### 写入用法示例

```python
import datetime as dt
import numpy as np
import turboxlsx as tx

# 1) 一行写行数据 / 列字典 / 多 Sheet 字典
tx.write("rows.xlsx", [[1, "alice", 99.5], [2, "bob", 120.0]], headers=["id", "name", "score"])
tx.write(
    "cols.xlsx",
    {"id": np.arange(1000), "val": np.linspace(0, 1, 1000)},
    freeze_panes=(1, 0),            # 冻结首行表头
    auto_filter=True,               # 开启自动筛选
    col_widths=[12.0, 18.0],        # 设置列宽
)
tx.write("multi.xlsx", {"Sheet1": [[1, 2], [3, 4]], "Sheet2": {"a": [10, 20]}})

# 2) 直接写 2D NumPy 矩阵 / PyArrow Table / Polars & Pandas DataFrame
mat = np.random.rand(10_000, 8)
tx.write("matrix.xlsx", mat, headers=[f"f{i}" for i in range(8)])
# tx.write("df.xlsx", polars_df, native_dates=True)
# tx.write("df.xlsx", pandas_df, freeze_panes=(1, 0))

# 3) 导出到内存 bytes + 严格 NaN 校验 + 共享字符串模式
raw_bytes = tx.write(None, {"city": ["Shanghai", "Beijing"] * 1000}, shared_strings=True, compression_level=3)
# tx.write("strict.xlsx", [[float("nan")]], nan_policy="error")  # -> ValueError

# 4) Writer 高级用法：多 Sheet 混用列式并行与流式行写 + 原生日期 + 隐藏表/标签色
with tx.Writer("report.xlsx", compression_level=1, native_dates=True) as wb:
    # Sheet 1：列式模式（支持 add_column / write_columns，自动多核并行压缩）
    ws1 = wb.add_sheet(
        "Metrics",
        headers=["day", "id", "value"],
        freeze_panes=(1, 1),        # 同时冻结首行 + 首列
        auto_filter=True,
        col_widths={0: 14.0, 2: 16.0},
        tab_color="#1F4E78",
    )
    ws1.write_columns([[dt.date(2026, 12, 10), dt.date(2026, 12, 11)], [1, 2], [10.5, 20.5]])

    # Sheet 2：流式行写模式（可多次分批调用 write_rows，恒定 O(1) 内存）
    ws2 = wb.add_sheet("Logs", headers=["ts", "msg"], hidden=True)
    ws2.write_rows([[dt.datetime(2026, 12, 10, 9, 0, 0), "started"]])
    ws2.write_rows([[dt.datetime(2026, 12, 10, 9, 5, 0), "done"]])
```

> **提示**：同一个 `SheetWriter` 内需选择单一模式（流式 `write_rows` **或** 列式 `write_columns`/`add_column`，混用会抛出 `ValueError`）；同一个 `Writer` 下不同 Sheet 可各自自由选择。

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
