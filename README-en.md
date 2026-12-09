# turboxlsx

[简体中文](README.md) | **English** | [Rust Crate (`cargo add turboxlsx`)](README-rust.md)

High-performance Python 3.12+ library for reading and writing `.xlsx` files, powered by Rust (`pyo3` `abi3-py312`, `rawzip`, `flate2/zlib-rs`, `rayon`, SIMD XML scanning, and zero-dependency Arrow C Data Interface).

## Highlights

- **Ultra-fast Write**: Columnar SoA storage, 1D/2D zero-copy `PyBuffer` support (`numpy.ndarray`, `array.array`, `memoryview`), zero-copy Arrow C Stream / Polars / PyArrow / Pandas DataFrame writing, zero-allocation XML generation (`itoa` + `zmij`), streaming `O(1)` RAM row writer, and multi-sheet `rayon` parallel compression via `zlib-rs`.
- **Zero-Overhead Sheet Options**: `freeze_panes`, `auto_filter`, `col_widths`, `hidden`, `tab_color`, plus optional `native_dates=True` (static built-in date/datetime `xf` styles with zero dynamic style-table overhead).
- **Ultra-fast Read**: Lazy metadata open (`<1 ms`: `sheet_states`, `defined_names`, `ws.shape`, `ws.headers`), streaming early-exit row slicing (`start_row`/`end_row`), projection by column index or header name (`columns=["c0", "c2"]`), multi-sheet `rayon` parallel reads (`read_all` / `read(sheet=None)`), merged-cell inspection & auto-fill (`merged_cells` / `fill_merged=True`), and shared-string `PyUnicode` interning cache.
- **Zero-Dependency Arrow Interop**: Built-in Arrow PyCapsule (`__arrow_c_stream__`) export via `read_arrow()` — zero-boxing, zero-copy handoff to PyArrow / Polars / DuckDB without requiring `pyarrow` as a dependency.
- **Cross-platform Pure Rust**: Zero C toolchain dependencies; single `abi3-py312` wheel per platform covering Linux (x86_64 / aarch64), macOS (Apple Silicon), and Windows (x64).

## API Reference & Examples

### 1. Reading: `read()` / `read_arrow()` / `open()`

#### `tx.read(source, sheet=0, *, ...)` Parameters

| Parameter | Type | Default | Description |
|---|---|---|---|
| `source` | `str \| PathLike \| bytes \| bytearray \| memoryview` | required | Path to `.xlsx` file or in-memory bytes |
| `sheet` | `int \| str \| None` | `0` | 0-based sheet index (supports negative indexing like `-1`) or sheet name; pass **`None`** to read **all sheets in parallel** and return `dict[sheet_name, ...]` |
| `header` | `bool` | `True` | Used by `as_columns=True` and `read_arrow`: treat the first row as column names (`False` generates `col_0`, `col_1`, ...) |
| `start_row` | `int` | `0` | 0-based inclusive start row; earlier rows are skipped without allocation |
| `end_row` | `int \| None` | `None` | 0-based exclusive end row; **stops Deflate decompression immediately** once reached (early-exit) |
| `columns` | `Sequence[int \| str] \| None` | `None` | Column projection by 0-based index, header name, or mixed (e.g. `[0, "amount"]`); unselected columns are skipped at XML level |
| `skip_empty` | `bool` | `False` | Skip completely empty / formatting-only rows |
| `as_columns` | `bool` | `False` | `False` returns `list[list[Any]]`; `True` returns `dict[str, list[Any]]` |
| `dates` | `bool` | `True` | Automatically convert Excel date cells via `styles.xml` into `datetime.date` / `datetime.datetime`; `False` returns raw serial numbers |
| `fill_merged` | `bool` | `False` | Parse `<mergeCells>` in the same stream pass and fill each merged region with its top-left cell value |

> `tx.read_arrow(source, sheet=0, *, header=True, start_row=0, end_row=None, columns=None, skip_empty=False, dates=True, fill_merged=False)` shares the same parameters and returns a zero-copy `ArrowTable` (`__arrow_c_stream__`) consumable directly by PyArrow, Polars, and DuckDB.

#### Reading Examples

```python
import turboxlsx as tx

# 1) Basic row / columnar read
rows = tx.read("sales.xlsx")                                        # first sheet -> list[list[Any]]
cols = tx.read("sales.xlsx", sheet="Orders", as_columns=True)       # -> {"id": [...], "amount": [...]}

# 2) Early-exit partial read with column projection
part = tx.read("big.xlsx", start_row=0, end_row=1000, columns=["id", "city"])
part_by_idx = tx.read("big.xlsx", start_row=100, end_row=200, columns=[0, 2, 5], skip_empty=True)

# 3) Merged-cell auto-fill & raw date serials
filled = tx.read("report.xlsx", fill_merged=True)
raw_serials = tx.read("report.xlsx", dates=False)

# 4) Parallel multi-sheet read
all_sheets = tx.read("multi.xlsx", sheet=None, as_columns=True)     # -> {"Sheet1": {...}, "Sheet2": {...}}

# 5) Zero-copy Arrow export (no pyarrow dependency in turboxlsx)
import pyarrow as pa
tbl = pa.table(tx.read_arrow("big.xlsx", columns=["id", "amount"]))
# Or Polars: df = polars.from_arrow(tx.read_arrow("big.xlsx"))

# 6) Instant metadata inspection + constant-memory streaming batches
with tx.open("big.xlsx") as wb:
    print(wb.sheet_names)      # ['Orders', 'Logs'] (<1 ms, no sheet decompression)
    print(wb.sheet_states)     # {'Orders': 'visible', 'Logs': 'hidden'}
    print(wb.defined_names)    # {'TaxRate': 'Orders!$C$2'}

    ws = wb["Orders"]
    print(ws.shape)            # (100001, 10) from <dimension>
    print(ws.headers)          # ['id', 'city', 'amount', ...] (reads row 0 only)
    print(ws.merged_cells)     # [(1, 0, 3, 0), ...] (0-based inclusive)

    # Read a subset of sheets in parallel
    subset = wb.read_all(sheets=["Orders", -1], as_columns=True)

    # Constant-memory batch streaming (default batch_size=4096)
    for batch in ws.iter_rows(batch_size=4096, columns=["id", "amount"]):
        process(batch)
```

---

### 2. Writing: `write()` / `Writer()` / `add_sheet()`

#### `tx.write(target, data, *, ...)` & `Writer` / `add_sheet` Parameters

| Parameter | Scope | Type | Default | Description |
|---|---|---|---|---|
| `target` / `path` | `write` / `Writer` | `str \| PathLike \| None` | required / `None` | Output `.xlsx` path; pass `None` to `tx.write()` to return `bytes` in memory |
| `data` | `write` | rows / col dict / multi-sheet dict / 2D NumPy / DataFrame | required | Auto-detects row iterables, column dicts, multi-sheet dicts, 2D `ndarray`, Arrow streams (PyArrow/Polars), and Pandas DataFrames |
| `sheet` | `write` | `str` | `"Sheet1"` | Sheet name for single-sheet writes (multi-sheet dicts use dict keys) |
| `headers` | `write` / `add_sheet` | `Sequence[str] \| None` | `None` | First-row headers (inferred automatically for column dicts / DataFrames) |
| `compression_level` | `write` / `Writer` | `int` (`0..=9`) | `1` | Deflate level: `0` = stored (fastest), `1` = speed/size sweet spot, `6..9` = smaller files |
| `shared_strings` | `write` / `Writer` | `bool` | `False` | `False` = `inlineStr` (fastest, parallel multi-sheet); `True` = `sharedStrings.xml` (smaller for repeated strings) |
| `native_dates` | `write` / `Writer` | `bool` | `False` | `False` = ISO-8601 strings for `date`/`datetime`; `True` = native Excel serial numbers (`yyyy-mm-dd` / `yyyy-mm-dd hh:mm:ss`) |
| `nan_policy` | `write` / `Writer` | `"empty" \| "error"` | `"empty"` | Handling of `NaN`/`Inf`: `"empty"` writes blank cells, `"error"` raises `ValueError` |
| `freeze_panes` | `write` / `add_sheet` | `tuple[int, int] \| None` | `None` | Freeze `(rows, cols)`: `(1, 0)` freezes top row, `(0, 1)` freezes first column, `(1, 2)` freezes top 1 row + left 2 columns |
| `auto_filter` | `write` / `add_sheet` | `bool` | `False` | Enable Excel auto-filter dropdowns across the sheet data range |
| `col_widths` | `write` / `add_sheet` | `Sequence[float \| None] \| Mapping[int, float] \| None` | `None` | Fixed column widths as list (`[15, None, 25]`) or index map (`{0: 15, 2: 25}`), zero hot-loop overhead |
| `hidden` | `add_sheet` | `bool` | `False` | Hide the worksheet |
| `tab_color` | `add_sheet` | `str \| None` | `None` | Sheet tab hex color: `"#RRGGBB"`, `"RRGGBB"`, or `"AARRGGBB"` (e.g. `"#1F4E78"`) |

#### Writing Examples

```python
import datetime as dt
import numpy as np
import turboxlsx as tx

# 1) One-liner: rows, columnar dict, or multi-sheet dict
tx.write("rows.xlsx", [[1, "alice", 99.5], [2, "bob", 120.0]], headers=["id", "name", "score"])
tx.write(
    "cols.xlsx",
    {"id": np.arange(1000), "val": np.linspace(0, 1, 1000)},
    freeze_panes=(1, 0),            # freeze header row
    auto_filter=True,               # enable auto-filter
    col_widths=[12.0, 18.0],        # fixed column widths
)
tx.write("multi.xlsx", {"Sheet1": [[1, 2], [3, 4]], "Sheet2": {"a": [10, 20]}})

# 2) Direct 2D NumPy matrix / PyArrow Table / Polars & Pandas DataFrame write
mat = np.random.rand(10_000, 8)
tx.write("matrix.xlsx", mat, headers=[f"f{i}" for i in range(8)])
# tx.write("df.xlsx", polars_df, native_dates=True)
# tx.write("df.xlsx", pandas_df, freeze_panes=(1, 0))

# 3) In-memory bytes + shared strings + strict NaN validation
raw_bytes = tx.write(None, {"city": ["Shanghai", "Beijing"] * 1000}, shared_strings=True, compression_level=3)
# tx.write("strict.xlsx", [[float("nan")]], nan_policy="error")  # -> ValueError

# 4) Writer: mix columnar parallel & streaming sheets + native dates + hidden/tab_color
with tx.Writer("report.xlsx", compression_level=1, native_dates=True) as wb:
    # Sheet 1: columnar mode (add_column / write_columns, parallel multi-sheet compression)
    ws1 = wb.add_sheet(
        "Metrics",
        headers=["day", "id", "value"],
        freeze_panes=(1, 1),        # freeze top row + first column
        auto_filter=True,
        col_widths={0: 14.0, 2: 16.0},
        tab_color="#1F4E78",
    )
    ws1.write_columns([[dt.date(2026, 12, 10), dt.date(2026, 12, 11)], [1, 2], [10.5, 20.5]])

    # Sheet 2: streaming row mode (call write_rows in chunks with O(1) RAM)
    ws2 = wb.add_sheet("Logs", headers=["ts", "msg"], hidden=True)
    ws2.write_rows([[dt.datetime(2026, 12, 10, 9, 0, 0), "started"]])
    ws2.write_rows([[dt.datetime(2026, 12, 10, 9, 5, 0), "done"]])
```

> **Note**: Each `SheetWriter` uses a single mode (streaming `write_rows` **or** columnar `write_columns`/`add_column`; mixing raises `ValueError`). Different sheets in the same `Writer` can independently choose either mode.

## Benchmarks

Measured on **AMD Ryzen 7 255 (8 vCPU, Linux)** with **Python 3.13.5** (`turboxlsx 2.1.0`, `fastexcel 0.22.0`, `python-calamine 0.10.0`, `xlsxwriter 3.3.5`, `openpyxl 3.1.5`, `LibXL 5.3.0` pure C `-O3` baseline). Reproduce Python benchmarks with `python examples/bench.py`.

### Write Performance

| Workload | Library / Mode | Time | Throughput | Speedup vs Baseline |
|---|---|---:|---:|---:|
| **Multi-sheet Numeric**<br>(1,966,050 cells: 65,535×10 + 65,535×20) | **`turboxlsx` (Arrow Table, parallel)** | **0.086 s** | **22.77 M cells/s** | **50x** vs xlsxwriter / **30x** vs LibXL C |
| | **`turboxlsx` (NumPy columnar, parallel)** | **0.092 s** | **21.34 M cells/s** | **47x** vs xlsxwriter |
| | **`turboxlsx` (PyList columnar, parallel)** | **0.101 s** | **19.50 M cells/s** | **43x** vs xlsxwriter |
| | **`turboxlsx` (2D NumPy streaming)** | **0.115 s** | **17.12 M cells/s** | **38x** vs xlsxwriter |
| | **`turboxlsx` (Streaming `write_rows`)** | **0.140 s** | **14.09 M cells/s** | **31x** vs xlsxwriter |
| | `LibXL 5.3.0` (Pure C, zero Python overhead) | 2.560 s | 0.77 M cells/s | 1.7x |
| | `xlsxwriter` (`constant_memory=True`) | 4.336 s | 0.45 M cells/s | 1.0x |
| **Mixed Dataset**<br>(1,000,000 cells: 100k×10, int/float/str/bool/None) | **`turboxlsx` (`inlineStr`, `level=1`)** | **0.069 s** | **14.41 M cells/s** | **23x** vs LibXL C |
| | **`turboxlsx` (`shared_strings=True`, `level=1`)** | **0.092 s** | **10.90 M cells/s** | **17x** vs LibXL C |
| | `LibXL 5.3.0` (Pure C, zero Python overhead) | 1.571 s | 0.64 M cells/s | 1.0x |

### Read Performance

| Workload | Library / Mode | Time | Throughput | Relative Speed |
|---|---|---:|---:|---:|
| **Multi-sheet Numeric**<br>(1,966,050 cells) | **`turboxlsx` (`read_arrow` → PyArrow)** | **0.178 s** | **11.07 M cells/s** | **1.0x (fastest)** |
| | **`turboxlsx` (`read_all` parallel)** | **0.192 s** | **10.23 M cells/s** | 1.08x slower |
| | **`turboxlsx` (`read_rows` sequential)** | **0.240 s** | **8.18 M cells/s** | 1.35x slower |
| | `fastexcel` (`to_arrow`, zero Python boxing) | 0.460 s | 4.28 M cells/s | **2.6x slower** |
| | `fastexcel` (`to_arrow -> to_pydict`) | 0.494 s | 3.98 M cells/s | **2.8x slower** |
| | `python-calamine` (`to_python`) | 0.810 s | 2.43 M cells/s | **4.6x slower** |
| | `LibXL 5.3.0` (Pure C, zero Python overhead) | 3.692 s | 0.53 M cells/s | **20.7x slower** |
| **Mixed Dataset (SST)**<br>(1,000,000 cells: 100k×10) | **`turboxlsx` (`read_arrow` → PyArrow)** | **0.088 s** | **11.34 M cells/s** | **1.0x (fastest)** |
| | **`turboxlsx` (`read_columns`)** | **0.102 s** | **9.85 M cells/s** | 1.16x slower |
| | **`turboxlsx` (`read_rows`)** | **0.116 s** | **8.64 M cells/s** | 1.32x slower |
| | `fastexcel` (`to_arrow`) | 0.266 s | 3.75 M cells/s | **3.0x slower** |
| | `fastexcel` (`to_arrow -> to_pydict`) | 0.290 s | 3.45 M cells/s | **3.3x slower** |
| | `python-calamine` (`to_python`) | 0.484 s | 2.07 M cells/s | **5.5x slower** |
| | `openpyxl` (`read_only=True`) | 2.322 s | 0.43 M cells/s | **26.4x slower** |
| | `LibXL 5.3.0` (Pure C, zero Python overhead) | 2.462 s | 0.41 M cells/s | **28.0x slower** |
| **Partial Read + Column Name Projection**<br>(first 1,000 rows × `["c0", "c2"]` out of 100k×10) | **`turboxlsx` (`read_arrow` early-exit)** | **6.14 ms** | — | **1.0x (fastest)** |
| | **`turboxlsx` (`read` early-exit)** | **6.38 ms** | — | 1.04x slower |
| | `fastexcel` (`n_rows=999, use_columns`) | 251.25 ms | — | **41x slower** |
| | `LibXL 5.3.0` (`xlBookLoadPartiallyA`, Pure C) | 1105.95 ms | — | **180x slower** |

> Note: `turboxlsx` focuses on ultra-fast pure-data `.xlsx` I/O (no rich cell formatting on write); libraries such as `LibXL` and `openpyxl` support full formatting, formula editing, and legacy `.xls` / in-place workbook editing.

## Development

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install maturin pytest openpyxl xlsxwriter numpy pyarrow
maturin develop --release
pytest
```
