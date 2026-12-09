from array import array
import datetime as dt
import math
from pathlib import Path
import zipfile

import openpyxl
import pytest
import xlsxwriter

import turboxlsx as tx


def test_write_and_read_columnar_roundtrip(tmp_path: Path):
    out = tmp_path / "col.xlsx"
    with tx.Writer(out, compression_level=1) as wb:
        ws = wb.add_sheet("Data", headers=["i", "f", "b", "s", "d", "mixed"])
        ws.add_column([1, 2, None, 10**15])
        ws.add_column([1.5, float("nan"), float("inf"), -2.25])
        ws.add_column([True, False, None, True])
        ws.add_column(["hello", "a < b & c > d", " padded \n", None])
        ws.add_column([
            dt.date(2026, 12, 10),
            dt.datetime(2026, 1, 5, 9, 8, 7),
            dt.datetime(2026, 1, 5, 9, 8, 7, 123456),
            None,
        ])
        ws.add_column([1, "two", 3.5, False])

    # Verify with openpyxl (strict third-party reader)
    owb = openpyxl.load_workbook(out)
    assert owb.sheetnames == ["Data"]
    ows = owb["Data"]
    op_rows = [list(r) for r in ows.iter_rows(values_only=True)]
    assert op_rows[0] == ["i", "f", "b", "s", "d", "mixed"]
    assert op_rows[1] == [1, 1.5, True, "hello", "2026-12-10", 1]
    assert op_rows[2] == [2, None, False, "a < b & c > d", "2026-01-05T09:08:07", "two"]
    assert op_rows[3] == [None, None, None, " padded \n", "2026-01-05T09:08:07.123456", 3.5]
    assert op_rows[4] == [10**15, -2.25, True, None, None, False]

    # Verify with turboxlsx reader
    tx_rows = tx.read(out)
    assert tx_rows == op_rows

    # Columnar read
    cols = tx.read(out, as_columns=True, header=True)
    assert cols["i"] == [1, 2, None, 10**15]
    assert cols["b"] == [True, False, None, True]
    assert cols["d"][0] == "2026-12-10"


def test_streaming_rows_and_multi_sheet_parallel(tmp_path: Path):
    out = tmp_path / "multi.xlsx"
    with tx.Writer(out, compression_level=1) as wb:
        ws1 = wb.add_sheet("Streamed", headers=["k", "v"])
        ws1.write_rows([[1, "a"], [2, "b"]])
        ws1.write_rows([[3, dt.date(2026, 5, 1)], [None, float("nan")]])

        ws2 = wb.add_sheet("ColBuf")
        ws2.write_columns({
            "arr_f": array("d", [1.0, 2.5, 3.75]),
            "arr_i": array("q", [10, 20, 30]),
        })

    with tx.open(out) as wb:
        assert wb.sheet_names == ["Streamed", "ColBuf"]
        assert len(wb) == 2
        assert wb["Streamed"].read_rows() == [
            ["k", "v"],
            [1, "a"],
            [2, "b"],
            [3, "2026-05-01"],
            [None, None],
        ]
        assert wb[-1].read_columns(header=True) == {
            "arr_f": [1, 2.5, 3.75],
            "arr_i": [10, 20, 30],
        }


def test_numpy_buffer_zero_copy_if_available():
    np = pytest.importorskip("numpy")
    raw = tx.write(
        None,
        {
            "f64": np.array([1.25, 2.5, np.nan], dtype=np.float64),
            "i64": np.array([100, -200, 300], dtype=np.int64),
            "i32": np.array([1, 2, 3], dtype=np.int32),
            "flag": np.array([True, False, True], dtype=np.bool_),
        },
    )
    assert isinstance(raw, bytes)
    cols = tx.read(raw, as_columns=True, header=True)
    assert cols == {
        "f64": [1.25, 2.5, None],
        "i64": [100, -200, 300],
        "i32": [1, 2, 3],
        "flag": [True, False, True],
    }


def test_shared_strings_and_memory_bytes_io():
    raw = tx.write(
        None,
        {"city": ["Shanghai", "Beijing", "Shanghai", "Shanghai", None]},
        shared_strings=True,
    )
    assert isinstance(raw, bytes)
    # Confirm xl/sharedStrings.xml exists inside zip
    import io
    with zipfile.ZipFile(io.BytesIO(raw)) as zf:
        assert "xl/sharedStrings.xml" in zf.namelist()

    assert tx.read(raw, as_columns=True) == {
        "city": ["Shanghai", "Beijing", "Shanghai", "Shanghai", None]
    }
    assert tx.read(memoryview(raw), as_columns=True)["city"][0] == "Shanghai"


def test_read_partial_rows_projection_and_iter_batches():
    rows_in = [[i, f"row-{i}", i * 0.5, i % 2 == 0] for i in range(500)]
    raw = tx.write(None, rows_in)

    part = tx.read(raw, start_row=100, end_row=110, columns=[0, 3])
    assert len(part) == 10
    assert part[0] == [100, True]
    assert part[-1] == [109, False]

    with tx.open(raw) as wb:
        ws = wb[0]
        batches = list(ws.iter_rows(batch_size=120, start_row=10, end_row=260, columns=[0, 1]))
        assert [len(b) for b in batches] == [120, 120, 10]
        assert batches[0][0] == [10, "row-10"]
        assert batches[-1][-1] == [259, "row-259"]


def test_read_external_xlsxwriter_dates_formulas_errors_richtext(tmp_path: Path):
    path = tmp_path / "external.xlsx"
    wb = xlsxwriter.Workbook(str(path))
    ws = wb.add_worksheet("Ext")
    date_fmt = wb.add_format({"num_format": "yyyy-mm-dd"})
    dt_fmt = wb.add_format({"num_format": "yyyy-mm-dd hh:mm:ss"})
    bold = wb.add_format({"bold": True})

    ws.write_datetime(0, 0, dt.date(2026, 12, 10), date_fmt)
    ws.write_datetime(0, 1, dt.datetime(2026, 12, 10, 14, 30, 0), dt_fmt)
    ws.write_formula(0, 2, "=1+2", None, 3)
    ws.write_formula(0, 3, '=CONCAT("a","b")', None, "ab")
    ws.write_rich_string(0, 4, "hello ", bold, "world")
    ws.write_formula(0, 5, "=1/0", None, "#DIV/0!")
    wb.close()

    rows_dates = tx.read(path, dates=True)
    assert rows_dates[0][0] == dt.date(2026, 12, 10)
    assert rows_dates[0][1] == dt.datetime(2026, 12, 10, 14, 30, 0)
    assert rows_dates[0][2] == 3
    assert rows_dates[0][3] == "ab"
    assert rows_dates[0][4] == "hello world"
    assert rows_dates[0][5] == "#DIV/0!"

    rows_raw = tx.read(path, dates=False)
    assert rows_raw[0][0] == 46366
    assert math.isclose(rows_raw[0][1], 46366.604166666664, rel_tol=1e-9)


def test_error_handling_and_mode_exclusivity(tmp_path: Path):
    # Mix streaming and columnar in same sheet -> ValueError
    wb = tx.Writer()
    ws = wb.add_sheet("S1")
    ws.add_column([1, 2, 3])
    with pytest.raises(ValueError):
        ws.write_rows([[4, 5]])

    # nan_policy="error"
    with pytest.raises(ValueError):
        tx.write(None, [[float("nan")]], nan_policy="error")

    # Invalid sheet name & duplicate sheet name
    wb2 = tx.Writer()
    with pytest.raises(ValueError):
        wb2.add_sheet("bad/name")
    wb2.add_sheet("Dup")
    with pytest.raises(ValueError):
        wb2.add_sheet("dup")

    # Empty workbook save -> ValueError
    with pytest.raises(ValueError):
        tx.Writer().to_bytes()

    # Non-existent path -> OSError
    with pytest.raises(OSError):
        tx.open(tmp_path / "does_not_exist.xlsx")

    # Out of bounds sheet selector
    raw = tx.write(None, [[1]])
    with tx.open(raw) as r:
        with pytest.raises(IndexError):
            _ = r[5]
        with pytest.raises(ValueError):
            _ = r["Missing"]


def test_reader_close_releases_mmap_handle(tmp_path: Path):
    # Write a file > 256 KB so ZipSource takes the Mmap path
    path = tmp_path / "large_mmap.xlsx"
    tx.write(
        path,
        [[i, f"payload-text-{i:08d}", i * 0.25] for i in range(15_000)],
        compression_level=0,
    )
    assert path.stat().st_size > 256 * 1024

    with tx.open(path) as wb:
        ws = wb[0]
        it = ws.iter_rows(batch_size=5000)
        first_batch = next(it)
        assert len(first_batch) == 5000
        it.close()
        assert list(it) == []

    # After context exit, both wb and ws (still in scope) must reject further access
    with pytest.raises(ValueError, match="closed"):
        _ = wb.sheet_names
    with pytest.raises(ValueError, match="closed"):
        _ = ws.read_rows()

    # close() is idempotent
    wb.close()

    # On Windows, unlinking succeeds only if Mmap was actually dropped while wb/ws stay in scope
    path.unlink()
    assert not path.exists()


def test_metadata_inspection_and_column_name_projection(tmp_path: Path):
    path = tmp_path / "meta.xlsx"
    wb = xlsxwriter.Workbook(str(path))
    ws1 = wb.add_worksheet("Main")
    ws1.write_row(0, 0, ["id", "name", "amount", "flag"])
    for i in range(1, 21):
        ws1.write_row(i, 0, [i, f"u{i}", i * 1.5, i % 2 == 0])
    ws2 = wb.add_worksheet("Secret")
    ws2.hide()
    ws2.write_row(0, 0, ["x"])
    wb.define_name("TaxRate", "=Main!$C$2")
    wb.close()

    with tx.open(path) as r:
        assert r.sheet_states == {"Main": "visible", "Secret": "hidden"}
        assert r.defined_names == {"TaxRate": "Main!$C$2"}
        ws = r["Main"]
        assert ws.shape == (21, 4)
        assert ws.headers == ["id", "name", "amount", "flag"]

        # Project by column names (and mixed int + str)
        cols = ws.read_columns(columns=["amount", "id"])
        assert list(cols.keys()) == ["amount", "id"]
        assert cols["id"][:3] == [1, 2, 3]
        assert cols["amount"][:3] == [1.5, 3.0, 4.5]

        rows = ws.read_rows(end_row=4, columns=[0, "flag"])
        assert rows == [["id", "flag"], [1, False], [2, True], [3, False]]

        batches = list(ws.iter_rows(batch_size=10, columns=["name"]))
        assert sum(len(b) for b in batches) == 21
        assert batches[0][1] == ["u1"]

        with pytest.raises(ValueError, match="not found"):
            ws.read_rows(columns=["nonexistent"])


def test_write_sheet_options_and_native_dates(tmp_path: Path):
    out = tmp_path / "opts.xlsx"
    d1 = dt.date(2026, 12, 10)
    dt1 = dt.datetime(2026, 12, 10, 14, 30, 0)
    with tx.Writer(out, native_dates=True) as wb:
        ws = wb.add_sheet(
            "Report",
            headers=["date", "ts", "val"],
            freeze_panes=(1, 1),
            auto_filter=True,
            col_widths=[14.0, 22.0, 10.5],
            tab_color="#1F4E78",
        )
        ws.write_columns([[d1, None], [dt1, dt1], [100, 200]])

        ws_hid = wb.add_sheet("HiddenLog", headers=["when", "msg"], hidden=True, auto_filter=True)
        ws_hid.write_rows([[d1, "ok"], [dt1, "done"]])

    # Verify with openpyxl (strict OOXML check)
    owb = openpyxl.load_workbook(out)
    ows = owb["Report"]
    assert ows.freeze_panes == "B2"
    assert ows.auto_filter.ref == "A1:C3"
    assert ows.column_dimensions["A"].width == 14.0
    assert ows.column_dimensions["B"].width == 22.0
    assert ows.sheet_properties.tabColor.rgb == "FF1F4E78"
    assert owb["HiddenLog"].sheet_state == "hidden"
    assert owb["HiddenLog"].auto_filter.ref == "A1:B3"
    assert ows["A2"].value == dt.datetime(2026, 12, 10, 0, 0)
    assert ows["B2"].value == dt1

    # Verify roundtrip with turboxlsx
    with tx.open(out) as r:
        assert r.sheet_states == {"Report": "visible", "HiddenLog": "hidden"}
        assert r["Report"].shape == (3, 3)
        rows = r["Report"].read_rows(dates=True)
        assert rows[1] == [d1, dt1, 100]
        assert rows[2] == [None, dt1, 200]
        hrows = r["HiddenLog"].read_rows(dates=True)
        assert hrows[1] == [d1, "ok"]
        assert hrows[2] == [dt1, "done"]


def test_parallel_read_all_sheets():
    raw = tx.write(
        None,
        {
            "S1": {"a": [1, 2, 3], "b": ["x", "y", "z"]},
            "S2": {"k": [10, 20], "v": [1.5, 2.5]},
            "S3": {"flag": [True, False]},
        },
        shared_strings=True,
    )
    assert isinstance(raw, bytes)

    all_rows = tx.read(raw, sheet=None)
    assert set(all_rows.keys()) == {"S1", "S2", "S3"}
    assert all_rows["S1"] == [["a", "b"], [1, "x"], [2, "y"], [3, "z"]]
    assert all_rows["S2"] == [["k", "v"], [10, 1.5], [20, 2.5]]
    assert all_rows["S3"] == [["flag"], [True], [False]]

    with tx.open(raw) as wb:
        sel = wb.read_all(sheets=["S3", 0], as_columns=True)
        assert list(sel.keys()) == ["S3", "S1"]
        assert sel["S3"] == {"flag": [True, False]}
        assert sel["S1"] == {"a": [1, 2, 3], "b": ["x", "y", "z"]}


def test_merged_cells_and_fill_merged(tmp_path: Path):
    path = tmp_path / "merged.xlsx"
    wb = xlsxwriter.Workbook(str(path))
    ws = wb.add_worksheet("Report")
    ws.write_row(0, 0, ["Dept", "Team", "Val"])
    ws.merge_range("A2:A4", "Engineering")
    ws.write_row(1, 1, ["Core", 10])
    ws.write_row(2, 1, ["Data", 20])
    ws.write_row(3, 1, ["Infra", 30])
    ws.merge_range("B5:C5", "Total")
    wb.close()

    with tx.open(path) as r:
        assert r["Report"].merged_cells == [(1, 0, 3, 0), (4, 1, 4, 2)]

    raw_rows = tx.read(path, fill_merged=False)
    assert raw_rows[2][0] is None
    assert raw_rows[3][0] is None

    filled_rows = tx.read(path, fill_merged=True)
    assert filled_rows == [
        ["Dept", "Team", "Val"],
        ["Engineering", "Core", 10],
        ["Engineering", "Data", 20],
        ["Engineering", "Infra", 30],
        [None, "Total", "Total"],
    ]

    # Column projection + fill_merged
    cols = tx.read(path, columns=["Dept", "Team"], as_columns=True, fill_merged=True)
    assert cols["Dept"] == ["Engineering", "Engineering", "Engineering", None]
    assert cols["Team"] == ["Core", "Data", "Infra", "Total"]

    cols_all = tx.read(path, as_columns=True, fill_merged=True)
    assert cols_all["Val"] == [10, 20, 30, "Total"]


def test_arrow_zero_copy_roundtrip_and_2d_numpy():
    pa = pytest.importorskip("pyarrow")
    np = pytest.importorskip("numpy")

    # 1. Arrow Table -> turboxlsx write -> turboxlsx read_arrow -> PyArrow Table
    src_tbl = pa.table({
        "i64": pa.array([1, 2, None, 4], type=pa.int64()),
        "f64": pa.array([1.5, None, 3.25, -4.0], type=pa.float64()),
        "flag": pa.array([True, False, None, True], type=pa.bool_()),
        "text": pa.array(["alpha", "beta & gamma", None, "delta"], type=pa.string()),
        "day": pa.array([dt.date(2026, 12, 10), None, dt.date(2026, 1, 1), dt.date(2025, 6, 15)], type=pa.date32()),
        "ts": pa.array(
            [dt.datetime(2026, 12, 10, 14, 30, 0), dt.datetime(2026, 1, 1, 0, 0, 0), None, dt.datetime(2025, 5, 5, 8, 15, 0)],
            type=pa.timestamp("us"),
        ),
    })

    raw = tx.write(None, src_tbl, native_dates=True)
    assert isinstance(raw, bytes)

    arrow_obj = tx.read_arrow(raw, dates=True)
    assert arrow_obj.num_rows == 4
    assert arrow_obj.num_columns == 6
    assert arrow_obj.column_names == ["i64", "f64", "flag", "text", "day", "ts"]

    dst_tbl = pa.table(arrow_obj)
    assert dst_tbl.to_pydict() == src_tbl.to_pydict()

    # Consuming the stream a second time raises ValueError
    with pytest.raises(ValueError, match="consumed"):
        pa.table(arrow_obj)

    # 2. 2D NumPy matrix direct write
    mat = np.arange(12, dtype=np.float64).reshape(4, 3)
    raw_mat = tx.write(None, mat, headers=["a", "b", "c"])
    assert isinstance(raw_mat, bytes)
    mat_tbl = pa.table(tx.read_arrow(raw_mat))
    assert mat_tbl.to_pydict() == {
        "a": [0, 3, 6, 9],
        "b": [1, 4, 7, 10],
        "c": [2, 5, 8, 11],
    }
