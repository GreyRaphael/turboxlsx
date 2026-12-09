# turboxlsx

[简体中文](README.md) | **English**

High-performance Python 3.12+ library for reading and writing `.xlsx` files, powered by Rust (`pyo3` abi3-py312, `rawzip`, `flate2/zlib-rs`, `rayon`, SIMD XML scanning).

## Highlights

- **Ultra-fast Write**: Columnar SoA storage, zero-copy `PyBuffer` support (`numpy.ndarray`, `array.array`, `memoryview`), zero-allocation XML generation (`itoa` + `zmij`), streaming `O(1)` RAM row writer, and multi-sheet `rayon` parallel compression via `zlib-rs`.
- **Ultra-fast Read**: Lazy metadata open (`<1 ms`), on-demand sheet loading, streaming early-exit row slicing (`start_row`/`end_row`), column projection, shared-string `PyUnicode` interning cache, and `dates=True/False` toggle.
- **Simple Pythonic API**: One-liner `read()`/`write()` plus context-managed `open()`/`Writer()` for streaming & multi-sheet workbooks.
- **Cross-platform**: Pure Rust with zero C toolchain dependencies; single `abi3-py312` wheel per platform covering Linux, macOS, and Windows (Python 3.12+).

## Usage

### One-liners

```python
import turboxlsx as tx

# Write rows or columnar dict (supports list, numpy.ndarray, array.array)
tx.write("out.xlsx", [[1, "alice", 99.5], [2, "bob", 120.0]], headers=["id", "name", "score"])
tx.write("cols.xlsx", {"id": [1, 2, 3], "val": [1.5, 2.5, 3.5]})

# Read rows or columns
rows = tx.read("out.xlsx")
cols = tx.read("out.xlsx", as_columns=True, header=True)
part = tx.read("out.xlsx", start_row=1, end_row=100, columns=[0, 2], dates=True)
```

### Multi-sheet, Streaming & In-Memory

```python
import turboxlsx as tx

# Write multiple sheets (each sheet picks streaming row mode OR columnar mode)
with tx.Writer("report.xlsx", compression_level=1) as wb:
    ws1 = wb.add_sheet("Metrics", headers=["id", "value"])
    ws1.write_columns([[1, 2, 3], [10.5, 20.5, 30.5]])

    ws2 = wb.add_sheet("Logs", headers=["ts", "msg"])
    ws2.write_rows([[1, "started"], [2, "done"]])

# In-memory bytes
raw_bytes = tx.write(None, [[1, "a"], [2, "b"]])

# Streaming read with constant memory
with tx.open("report.xlsx") as wb:
    print(wb.sheet_names)
    for batch in wb["Logs"].iter_rows(batch_size=4096):
        ...
```

## Benchmarks

Measured on **AMD Ryzen 7 255 (8 vCPU, Linux)** with **Python 3.13.5** (`turboxlsx 2.0.0`, `fastexcel 0.22.0`, `python-calamine 0.10.0`, `xlsxwriter 3.3.5`, `openpyxl 3.1.5`, `LibXL 5.3.0` pure C `-O3` baseline). Reproduce Python benchmarks with `python examples/bench.py`.

### Write Performance

| Workload | Library / Mode | Time | Throughput | Speedup vs Baseline |
|---|---|---:|---:|---:|
| **Multi-sheet Numeric**<br>(1,966,050 cells: 65,535×10 + 65,535×20) | **`turboxlsx` (NumPy columnar, parallel)** | **0.081 s** | **24.30 M cells/s** | **49x** vs xlsxwriter / **31x** vs LibXL C |
| | **`turboxlsx` (PyList columnar, parallel)** | **0.099 s** | **19.76 M cells/s** | **40x** vs xlsxwriter |
| | **`turboxlsx` (Streaming `write_rows`)** | **0.139 s** | **14.16 M cells/s** | **29x** vs xlsxwriter |
| | `LibXL 5.3.0` (Pure C, zero Python overhead) | 2.560 s | 0.77 M cells/s | 1.6x |
| | `xlsxwriter` (`constant_memory=True`) | 3.972 s | 0.49 M cells/s | 1.0x |
| **Mixed Dataset**<br>(1,000,000 cells: 100k×10, int/float/str/bool/None) | **`turboxlsx` (`inlineStr`, `level=1`)** | **0.072 s** | **13.96 M cells/s** | **22x** vs LibXL C |
| | **`turboxlsx` (`shared_strings=True`, `level=1`)** | **0.097 s** | **10.36 M cells/s** | **16x** vs LibXL C |
| | `LibXL 5.3.0` (Pure C, zero Python overhead) | 1.571 s | 0.64 M cells/s | 1.0x |

### Read Performance

| Workload | Library / Mode | Time | Throughput | Relative Speed |
|---|---|---:|---:|---:|
| **Multi-sheet Numeric**<br>(1,966,050 cells) | **`turboxlsx` (`read_rows`)** | **0.228 s** | **8.62 M cells/s** | **1.0x (fastest)** |
| | `fastexcel` (`to_arrow`, zero Python boxing) | 0.458 s | 4.30 M cells/s | 2.0x slower |
| | `fastexcel` (`to_arrow -> to_pydict`) | 0.479 s | 4.10 M cells/s | 2.1x slower |
| | `python-calamine` (`to_python`) | 0.800 s | 2.46 M cells/s | 3.5x slower |
| | `LibXL 5.3.0` (Pure C, zero Python overhead) | 3.692 s | 0.53 M cells/s | 16.2x slower |
| **Mixed Dataset (SST)**<br>(1,000,000 cells: 100k×10) | **`turboxlsx` (`read_columns`)** | **0.110 s** | **9.07 M cells/s** | **1.0x (fastest)** |
| | **`turboxlsx` (`read_rows`)** | **0.120 s** | **8.30 M cells/s** | 1.09x slower |
| | `fastexcel` (`to_arrow`) | 0.278 s | 3.60 M cells/s | 2.5x slower |
| | `fastexcel` (`to_arrow -> to_pydict`) | 0.299 s | 3.35 M cells/s | 2.7x slower |
| | `python-calamine` (`to_python`) | 0.458 s | 2.18 M cells/s | 4.2x slower |
| | `LibXL 5.3.0` (Pure C, zero Python overhead) | 2.462 s | 0.41 M cells/s | 22.4x slower |
| | `openpyxl` (`read_only=True`) | 3.227 s | 0.31 M cells/s | 29.3x slower |
| **Partial Read + Column Projection**<br>(first 1,000 rows × 2 cols out of 100k×10) | **`turboxlsx` (streaming early-exit)** | **6.31 ms** | — | **1.0x (fastest)** |
| | `fastexcel` (`n_rows=999, use_columns`) | 245.82 ms | — | **39x slower** |
| | `LibXL 5.3.0` (`xlBookLoadPartiallyA`, Pure C) | 1105.95 ms | — | **175x slower** |

> Note: `turboxlsx` intentionally skips style/formatting on write to maximize pure-data `.xlsx` throughput; libraries such as `LibXL` and `openpyxl` support full formatting, formulas, and legacy `.xls` / in-place workbook editing.

## Development

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install maturin pytest openpyxl xlsxwriter numpy
maturin develop --release
pytest
```
