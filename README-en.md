# turboxlsx

[简体中文](README.md) | **English**

High-performance Python 3.12+ library for reading and writing `.xlsx` files, powered by Rust (`pyo3` `abi3-py312`, `rawzip`, `flate2/zlib-rs`, `rayon`, SIMD XML scanning, and zero-dependency Arrow C Data Interface).

## Highlights

- **Ultra-fast Write**: Columnar SoA storage, 1D/2D zero-copy `PyBuffer` support (`numpy.ndarray`, `array.array`, `memoryview`), zero-copy Arrow C Stream / Polars / PyArrow / Pandas DataFrame writing, zero-allocation XML generation (`itoa` + `zmij`), streaming `O(1)` RAM row writer, and multi-sheet `rayon` parallel compression via `zlib-rs`.
- **Zero-Overhead Sheet Options**: `freeze_panes`, `auto_filter`, `col_widths`, `hidden`, `tab_color`, plus optional `native_dates=True` (static built-in date/datetime `xf` styles with zero dynamic style-table overhead).
- **Ultra-fast Read**: Lazy metadata open (`<1 ms`: `sheet_states`, `defined_names`, `ws.shape`, `ws.headers`), streaming early-exit row slicing (`start_row`/`end_row`), projection by column index or header name (`columns=["c0", "c2"]`), multi-sheet `rayon` parallel reads (`read_all` / `read(sheet=None)`), merged-cell inspection & auto-fill (`merged_cells` / `fill_merged=True`), and shared-string `PyUnicode` interning cache.
- **Zero-Dependency Arrow Interop**: Built-in Arrow PyCapsule (`__arrow_c_stream__`) export via `read_arrow()` — zero-boxing, zero-copy handoff to PyArrow / Polars / DuckDB without requiring `pyarrow` as a dependency.
- **Cross-platform Pure Rust**: Zero C toolchain dependencies; single `abi3-py312` wheel per platform covering Linux (x86_64 / aarch64), macOS (Apple Silicon), and Windows (x64).

## Usage

### One-liners & Arrow / DataFrame Interop

```python
import turboxlsx as tx

# Write rows, columnar dict, 2D NumPy array, or DataFrame (Polars / PyArrow / Pandas)
tx.write("out.xlsx", [[1, "alice", 99.5], [2, "bob", 120.0]], headers=["id", "name", "score"])
tx.write("cols.xlsx", {"id": [1, 2, 3], "val": [1.5, 2.5, 3.5]}, freeze_panes=(1, 0), auto_filter=True)

# Read rows, columns, all sheets in parallel, or sliced by header names
rows = tx.read("out.xlsx")
cols = tx.read("out.xlsx", as_columns=True, header=True)
all_sheets = tx.read("out.xlsx", sheet=None)  # parallel multi-sheet read
part = tx.read("out.xlsx", start_row=0, end_row=100, columns=["id", "score"], dates=True)

# Zero-copy export to PyArrow / Polars (no pyarrow dependency in turboxlsx)
import pyarrow as pa
tbl = pa.table(tx.read_arrow("out.xlsx"))
```

### Multi-sheet, Streaming, Merged Cells & In-Memory

```python
import datetime as dt
import turboxlsx as tx

# Write multiple sheets (each sheet picks streaming row mode OR columnar mode)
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

# In-memory bytes
raw_bytes = tx.write(None, [[1, "a"], [2, "b"]])

# Instant metadata inspection, merged-cell fill, and constant-memory streaming read
with tx.open("report.xlsx") as wb:
    print(wb.sheet_names, wb.sheet_states, wb.defined_names)
    ws = wb["Metrics"]
    print(ws.shape, ws.headers, ws.merged_cells)
    rows = ws.read_rows(fill_merged=True)
    for batch in wb["Logs"].iter_rows(batch_size=4096):
        ...
```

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
