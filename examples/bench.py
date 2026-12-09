"""Fair read/write performance benchmark for turboxlsx v2.0."""

from __future__ import annotations

from pathlib import Path
import tempfile
import time

import fastexcel
import numpy as np
import openpyxl
import pyarrow as pa
from python_calamine import CalamineWorkbook
import xlsxwriter

import turboxlsx as tx


def fmt_rate(cells: int, elapsed: float) -> str:
    return f"{elapsed:.3f}s  ({cells / elapsed / 1_000_000:.2f} M cells/s)"


def bench_numeric_multi_sheet(tmp: Path) -> None:
    rows = 65_535
    c1, c2 = 10, 20
    total_cells = rows * (c1 + c2)
    h1 = [f"col_{i}" for i in range(c1)]
    h2 = [f"col_{i}" for i in range(c2)]

    cols1_np = [np.arange(rows, dtype=np.float64) + j for j in range(c1)]
    cols2_np = [np.arange(rows, dtype=np.float64) + j for j in range(c2)]
    mat1_np = np.column_stack(cols1_np)
    mat2_np = np.column_stack(cols2_np)
    pa_tbl1 = pa.table(dict(zip(h1, cols1_np)))
    pa_tbl2 = pa.table(dict(zip(h2, cols2_np)))
    cols1_py = [a.tolist() for a in cols1_np]
    cols2_py = [a.tolist() for a in cols2_np]
    rows1_py = [[float(i + j) for j in range(c1)] for i in range(rows)]
    rows2_py = [[float(i + j) for j in range(c2)] for i in range(rows)]

    print(f"\n=== 1. Multi-sheet Numeric Write ({total_cells:,} cells: 65535x10 + 65535x20) ===")

    p = tmp / "tx_np.xlsx"
    t0 = time.perf_counter()
    with tx.Writer(p, compression_level=1) as wb:
        wb.add_sheet("S1", h1).write_columns(cols1_np)
        wb.add_sheet("S2", h2).write_columns(cols2_np)
    print(f"  turboxlsx (NumPy columnar, parallel):   {fmt_rate(total_cells, time.perf_counter() - t0)}")

    p_pa = tmp / "tx_arrow_w.xlsx"
    t0 = time.perf_counter()
    tx.write(p_pa, {"S1": pa_tbl1, "S2": pa_tbl2}, compression_level=1)
    print(f"  turboxlsx (Arrow Table, parallel):      {fmt_rate(total_cells, time.perf_counter() - t0)}")

    p_mat = tmp / "tx_mat2d.xlsx"
    t0 = time.perf_counter()
    with tx.Writer(p_mat, compression_level=1) as wb:
        wb.add_sheet("S1", h1).write_rows(mat1_np)
        wb.add_sheet("S2", h2).write_rows(mat2_np)
    print(f"  turboxlsx (2D NumPy streaming):         {fmt_rate(total_cells, time.perf_counter() - t0)}")

    p = tmp / "tx_py_col.xlsx"
    t0 = time.perf_counter()
    with tx.Writer(p, compression_level=1) as wb:
        wb.add_sheet("S1", h1).write_columns(cols1_py)
        wb.add_sheet("S2", h2).write_columns(cols2_py)
    print(f"  turboxlsx (PyList columnar, parallel):  {fmt_rate(total_cells, time.perf_counter() - t0)}")

    p = tmp / "tx_stream.xlsx"
    t0 = time.perf_counter()
    with tx.Writer(p, compression_level=1) as wb:
        wb.add_sheet("S1", h1).write_rows(rows1_py)
        wb.add_sheet("S2", h2).write_rows(rows2_py)
    print(f"  turboxlsx (Streaming write_rows):       {fmt_rate(total_cells, time.perf_counter() - t0)}")

    p_xw = tmp / "xw_num.xlsx"
    t0 = time.perf_counter()
    wb = xlsxwriter.Workbook(str(p_xw), {"constant_memory": True})
    ws1 = wb.add_worksheet("S1")
    ws1.write_row(0, 0, h1)
    for r, row in enumerate(rows1_py, 1):
        ws1.write_row(r, 0, row)
    ws2 = wb.add_worksheet("S2")
    ws2.write_row(0, 0, h2)
    for r, row in enumerate(rows2_py, 1):
        ws2.write_row(r, 0, row)
    wb.close()
    print(f"  xlsxwriter (constant_memory=True):      {fmt_rate(total_cells, time.perf_counter() - t0)}")

    print(f"\n=== 2. Multi-sheet Numeric Read ({total_cells:,} cells) ===")
    t0 = time.perf_counter()
    with tx.open(p) as rwb:
        ta1 = pa.table(rwb["S1"].read_arrow())
        ta2 = pa.table(rwb["S2"].read_arrow())
    assert ta1.num_rows == rows and ta2.num_rows == rows
    print(f"  turboxlsx (read_arrow -> pyarrow):      {fmt_rate(total_cells, time.perf_counter() - t0)}")

    t0 = time.perf_counter()
    all_r = tx.read(p, sheet=None)
    assert len(all_r["S1"]) == rows + 1 and len(all_r["S2"]) == rows + 1
    print(f"  turboxlsx (read_all parallel):          {fmt_rate(total_cells, time.perf_counter() - t0)}")

    t0 = time.perf_counter()
    with tx.open(p) as rwb:
        r1 = rwb["S1"].read_rows()
        r2 = rwb["S2"].read_rows()
    assert len(r1) == rows + 1 and len(r2) == rows + 1
    print(f"  turboxlsx (read_rows sequential):       {fmt_rate(total_cells, time.perf_counter() - t0)}")

    t0 = time.perf_counter()
    fwb = fastexcel.read_excel(p)
    fr1 = fwb.load_sheet_by_name("S1").to_arrow()
    fr2 = fwb.load_sheet_by_name("S2").to_arrow()
    assert fr1.num_rows == rows and fr2.num_rows == rows
    print(f"  fastexcel (to_arrow):                   {fmt_rate(total_cells, time.perf_counter() - t0)}")

    t0 = time.perf_counter()
    fwb = fastexcel.read_excel(p)
    fd1 = fwb.load_sheet_by_name("S1").to_arrow().to_pydict()
    fd2 = fwb.load_sheet_by_name("S2").to_arrow().to_pydict()
    assert len(fd1["col_0"]) == rows and len(fd2["col_0"]) == rows
    print(f"  fastexcel (to_arrow -> pydict):         {fmt_rate(total_cells, time.perf_counter() - t0)}")

    t0 = time.perf_counter()
    cwb = CalamineWorkbook.from_path(str(p))
    cr1 = cwb.get_sheet_by_name("S1").to_python()
    cr2 = cwb.get_sheet_by_name("S2").to_python()
    assert len(cr1) == rows + 1 and len(cr2) == rows + 1
    print(f"  python-calamine (to_python):            {fmt_rate(total_cells, time.perf_counter() - t0)}")


def bench_mixed_read_write(tmp: Path) -> None:
    rows = 100_000
    cols = 10
    total_cells = rows * cols
    cities = ["Shanghai", "Beijing", "Shenzhen", "Hangzhou", "Chengdu"]
    data_cols = {
        "c0": np.arange(rows, dtype=np.int64),
        "c1": np.arange(rows, dtype=np.float64) * 1.25,
        "c2": [cities[i % 5] for i in range(rows)],
        "c3": [f"user_{i}" for i in range(rows)],
        "c4": np.array([i % 2 == 0 for i in range(rows)], dtype=np.bool_),
        "c5": np.arange(rows, dtype=np.int64) * 3,
        "c6": np.arange(rows, dtype=np.float64) * 0.5,
        "c7": [cities[(i + 2) % 5] for i in range(rows)],
        "c8": [f"item_{i % 200}" for i in range(rows)],
        "c9": [None if i % 10 == 0 else i for i in range(rows)],
    }

    print(f"\n=== 3. Mixed Dataset Write ({total_cells:,} cells: 100k x 10) ===")
    p_inline = tmp / "mixed_inline.xlsx"
    t0 = time.perf_counter()
    tx.write(p_inline, data_cols, compression_level=1, shared_strings=False)
    print(f"  turboxlsx (inlineStr, lvl=1):           {fmt_rate(total_cells, time.perf_counter() - t0)}  [{p_inline.stat().st_size / 1e6:.1f} MB]")

    p_sst = tmp / "mixed_sst.xlsx"
    t0 = time.perf_counter()
    tx.write(p_sst, data_cols, compression_level=1, shared_strings=True)
    print(f"  turboxlsx (shared_strings, lvl=1):      {fmt_rate(total_cells, time.perf_counter() - t0)}  [{p_sst.stat().st_size / 1e6:.1f} MB]")

    print(f"\n=== 4. Mixed Dataset Read Full ({total_cells:,} cells, SST file) ===")
    t0 = time.perf_counter()
    ta_mix = pa.table(tx.read_arrow(p_sst))
    assert ta_mix.num_rows == rows
    print(f"  turboxlsx (read_arrow -> pyarrow):      {fmt_rate(total_cells, time.perf_counter() - t0)}")

    t0 = time.perf_counter()
    res = tx.read(p_sst)
    assert len(res) == rows + 1
    print(f"  turboxlsx (read_rows):                  {fmt_rate(total_cells, time.perf_counter() - t0)}")

    t0 = time.perf_counter()
    res_c = tx.read(p_sst, as_columns=True)
    assert len(res_c["c0"]) == rows
    print(f"  turboxlsx (read_columns):               {fmt_rate(total_cells, time.perf_counter() - t0)}")

    t0 = time.perf_counter()
    fwb = fastexcel.read_excel(p_sst)
    fres = fwb.load_sheet_by_idx(0).to_arrow()
    assert fres.num_rows == rows
    print(f"  fastexcel (to_arrow):                   {fmt_rate(total_cells, time.perf_counter() - t0)}")

    t0 = time.perf_counter()
    fwb = fastexcel.read_excel(p_sst)
    fdict = fwb.load_sheet_by_idx(0).to_arrow().to_pydict()
    assert len(fdict["c0"]) == rows
    print(f"  fastexcel (to_arrow -> pydict):         {fmt_rate(total_cells, time.perf_counter() - t0)}")

    t0 = time.perf_counter()
    cwb = CalamineWorkbook.from_path(str(p_sst))
    cres = cwb.get_sheet_by_index(0).to_python()
    assert len(cres) == rows + 1
    print(f"  python-calamine (to_python):            {fmt_rate(total_cells, time.perf_counter() - t0)}")

    t0 = time.perf_counter()
    owb = openpyxl.load_workbook(p_sst, read_only=True)
    ores = list(owb.active.iter_rows(values_only=True))
    owb.close()
    assert len(ores) == rows + 1
    print(f"  openpyxl (read_only=True):              {fmt_rate(total_cells, time.perf_counter() - t0)}")

    print("\n=== 5. Partial Read (first 1,000 rows x 2 cols by name out of 100k x 10) ===")
    t0 = time.perf_counter()
    part = tx.read(p_sst, start_row=0, end_row=1000, columns=["c0", "c2"])
    assert len(part) == 1000
    print(f"  turboxlsx (early-exit + col names):     {(time.perf_counter() - t0) * 1000:.2f} ms")

    t0 = time.perf_counter()
    part_a = pa.table(tx.read_arrow(p_sst, start_row=0, end_row=1000, columns=["c0", "c2"]))
    assert part_a.num_rows == 999
    print(f"  turboxlsx (read_arrow early-exit):      {(time.perf_counter() - t0) * 1000:.2f} ms")

    t0 = time.perf_counter()
    fwb = fastexcel.read_excel(p_sst)
    fpart = fwb.load_sheet_by_idx(0, n_rows=999, use_columns=["c0", "c2"]).to_arrow()
    assert fpart.num_rows == 999
    print(f"  fastexcel (n_rows=999, use_columns):    {(time.perf_counter() - t0) * 1000:.2f} ms")


if __name__ == "__main__":
    with tempfile.TemporaryDirectory() as d:
        tmp = Path(d)
        bench_numeric_multi_sheet(tmp)
        bench_mixed_read_write(tmp)
