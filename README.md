# turboxlsx

High-performance Python 3.12+ library for reading and writing `.xlsx` files, powered by Rust (`pyo3` abi3-py312, `rawzip`, `flate2/zlib-rs`, `rayon`, SIMD XML scanning).

## Highlights

- **Ultra-fast Write**: Columnar SoA storage, zero-copy `PyBuffer` support (`numpy.ndarray`, `array.array`, `memoryview`), zero-allocation XML generation (`itoa` + `zmij`), streaming `O(1)` RAM row writer, and multi-sheet `rayon` parallel compression via `zlib-rs`.
- **Ultra-fast Read**: Lazy metadata open (`<1 ms`), on-demand sheet loading, streaming early-exit row slicing (`start_row`/`end_row`), column projection, shared-string `PyUnicode` interning cache, and `dates=True/False` toggle.
- **Simple Pythonic API**: One-liner `read()`/`write()` plus context-managed `open()`/`Writer()` for streaming & multi-sheet workbooks.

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

## Development

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install maturin pytest openpyxl xlsxwriter numpy
maturin develop --release
pytest
```
