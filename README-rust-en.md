# turboxlsx

[简体中文](README-rust.md) | **English** | [Python Package (`pip install turboxlsx`)](README-en.md)

Ultra-fast, pure-Rust `.xlsx` reader and writer built on `rawzip`, `flate2` (`zlib-rs` SIMD), `rayon`, `memchr`, `itoa`, `zmij`, `fast-float2`, and `memmap2`.

## Features

- **Zero C dependencies**: 100% pure Rust with SIMD acceleration (`zlib-rs`, `memchr`, `crc32fast`, `zmij`) across x86_64 and aarch64 (Linux, macOS, Windows).
- **Ultra-fast Writing**: Compact SoA (`ColumnData`) storage, contiguous `StringArena`, zero-allocation XML generation (`itoa` + `zmij`), constant `O(1)` RAM streaming row writer, and multi-sheet `rayon` + `zlib-rs` parallel compression.
- **Ultra-fast Reading**: Instant lazy open (`<1 ms`), streaming early-exit (`start_row..end_row`), column projection (`columns`), multi-sheet `rayon` parallel reading, contiguous `SharedStrings` arena, Excel 1900/1904 date detection, and merged-cell inspection/auto-fill.

## Installation

```bash
cargo add turboxlsx
```

By default (`default = []`), `turboxlsx` has **zero Python/PyO3 dependencies**.

---

## API Reference

### 1. Reading: `WorkbookReader` & `ReadOptions`

#### Open & Lazy Metadata Methods (`<1 ms`, no worksheet decompression)

| Method | Description |
|---|---|
| `WorkbookReader::open_path(path: impl AsRef<Path>) -> Result<Self>` | Open an `.xlsx` file on disk (auto-uses zero-copy `mmap` for files ≥ 256 KB) |
| `WorkbookReader::open_bytes(bytes: Vec<u8>) -> Result<Self>` | Open an `.xlsx` archive directly from in-memory bytes |
| `sheet_names(&self) -> Vec<&str>` | List all worksheet names |
| `sheet_states(&self) -> Vec<(&str, &str)>` | Sheet visibility states (`"visible"` / `"hidden"` / `"veryHidden"`) |
| `defined_names(&self) -> &[(String, String)]` | Workbook defined names |
| `sheet_count(&self) -> usize` | Total number of worksheets |
| `resolve_sheet_index_by_name(&self, name: &str) -> Result<usize>` | Resolve a sheet name to its 0-based index |
| `sheet_dimension(&self, sheet_idx: usize) -> Result<Option<(usize, usize)>>` | Fast `(rows, cols)` estimate from `<dimension>` without scanning sheet data |
| `read_header_strings(&self, sheet_idx: usize, row_idx: usize) -> Result<Vec<String>>` | Early-exit read of a single row as strings (ideal for header lookup) |
| `merged_cells(&self, sheet_idx: usize) -> Result<Vec<(usize, usize, usize, usize)>>` | Parse 0-based inclusive `(start_row, start_col, end_row, end_col)` merge ranges |
| `sst(&self) -> &SharedStrings` | Lazily parsed shared strings arena (`sst.get(idx)` resolves `ParsedCell::Sst(idx)`) |

#### Data Reading Methods

| Method | Description |
|---|---|
| `read_all_rows(&self, sheet_idx: usize, opts: ReadOptions) -> Result<(Vec<ParsedRow>, usize)>` | Read all matching rows from a sheet (padded to rectangular `width`) |
| `read_sheets_parallel(&self, sheet_indices: &[usize], opts: &ReadOptions) -> Result<Vec<(String, Vec<ParsedRow>, usize)>>` | Decompress and parse multiple sheets in parallel via `rayon` |
| `open_sheet_scanner(&self, sheet_idx: usize, opts: ReadOptions) -> Result<SheetScanner>` | Open a constant-memory streaming scanner (`scanner.next_row()?`) |

#### `ReadOptions` Fields

| Field | Type | Default | Description |
|---|---|---|---|
| `start_row` | `usize` | `0` | 0-based inclusive start row; earlier rows are skipped without allocation |
| `end_row` | `Option<usize>` | `None` | 0-based exclusive end row; **stops Deflate decompression immediately** once reached |
| `columns` | `Option<Vec<usize>>` | `None` | 0-based column index projection (preserves requested order; skips unselected columns) |
| `skip_empty` | `bool` | `false` | Skip completely empty / formatting-only rows |
| `dates` | `bool` | `true` | Decode Excel date cells via `styles.xml` into `ParsedCell::Date(ExcelDateTime)`; `false` returns raw numbers |
| `fill_merged` | `bool` | `false` | Parse `<mergeCells>` in the same stream pass and auto-fill merged regions (`false` = zero overhead) |

#### `ParsedCell` Variants

| Variant | Description |
|---|---|
| `ParsedCell::Empty` | Empty cell |
| `ParsedCell::Int(i64)` | Integer value (no `.`/`e`/`E` and fits `i64`) |
| `ParsedCell::Float(f64)` | Floating-point value parsed via `fast-float2` |
| `ParsedCell::Bool(bool)` | Boolean cell (`t="b"`) |
| `ParsedCell::Sst(u32)` | Shared-string index (resolve via `wb.sst().get(idx as usize)` without cloning) |
| `ParsedCell::Str(String)` | Inline string (`inlineStr`), cached formula string (`str`), or error string (e.g. `#DIV/0!`) |
| `ParsedCell::Date(ExcelDateTime)` | Date or DateTime (`dates: true`) |

---

### 2. Writing: `WorkbookWriter`, `SheetOptions` & `ColumnData`

#### Constructors & Core Methods

| Method | Parameters & Description |
|---|---|
| `WorkbookWriter::new(compression_level: u32, shared_strings: bool, nan_policy: NanPolicy)` | `compression_level`: `0..=9` (`0` = stored, `1` = speed/size sweet spot); `shared_strings`: `false` = `inlineStr` (fastest, parallel multi-sheet); `nan_policy`: `NanPolicy::Empty` or `NanPolicy::Error` |
| `WorkbookWriter::with_options(compression_level, shared_strings, native_dates, nan_policy)` | Same as `new`, plus `native_dates: bool` |
| `add_sheet(&mut self, name: &str, headers: Vec<String>) -> Result<usize>` | Add a sheet and return its 0-based `sheet_idx` |
| `add_sheet_with_options(&mut self, name: &str, headers: Vec<String>, options: SheetOptions) -> Result<usize>` | Add a sheet with freeze panes, auto-filter, column widths, hidden state, and tab color |
| `add_column(&mut self, sheet_idx: usize, col: ColumnData, header: Option<String>) -> Result<()>` | **Columnar mode**: append a strongly typed column |
| `write_row(&mut self, sheet_idx: usize, cells: &[CellValue]) -> Result<()>` | **Streaming mode**: serialize & compress row immediately with `O(1)` uncompressed RAM |
| `save_to_file(&mut self, path: impl AsRef<Path>) -> Result<()>` | Finalize and write `.xlsx` to disk (multi-sheet columnar sheets compress in parallel via `rayon`) |
| `save_to_bytes(&mut self) -> Result<Vec<u8>>` | Finalize and return the `.xlsx` archive as `Vec<u8>` |

> **Mode rule**: Each sheet uses either columnar mode (`add_column`) **or** streaming row mode (`write_row`); mixing returns an `Err`. Different sheets in the same workbook can independently choose either mode.

#### `SheetOptions` Fields

| Field | Type | Default | Description |
|---|---|---|---|
| `freeze_panes` | `Option<(usize, usize)>` | `None` | Freeze `(rows, cols)`, e.g. `Some((1, 0))` freezes header row, `Some((1, 1))` freezes top row + first column |
| `auto_filter` | `bool` | `false` | Enable Excel auto-filter across the sheet data range |
| `col_widths` | `Vec<(usize, f64)>` | `vec![]` | Fixed column widths as `(0-based col_idx, width)` pairs |
| `hidden` | `bool` | `false` | Hide the worksheet |
| `tab_color` | `Option<String>` | `None` | 8-hex ARGB tab color (e.g. `"FF1F4E78"`, or normalize with `turboxlsx::writer::xml_gen::normalize_tab_color("#1F4E78")?`) |

#### `ColumnData` & `CellValue`

| `ColumnData` Variant | Description |
|---|---|
| `Ints(Vec<i64>)` / `OptInts(Vec<Option<i64>>)` | Dense or nullable 64-bit integer column |
| `Floats(Vec<f64>)` / `OptFloats(Vec<Option<f64>>)` | Dense or nullable 64-bit float column |
| `Bools(Vec<bool>)` / `OptBools(Vec<Option<bool>>)` | Dense or nullable boolean column |
| `Strings(StringArena)` | Contiguous nullable string arena (`push(&str)` / `push_none()`) |
| `Dates(Vec<Option<i64>>)` / `DateTimes(Vec<Option<f64>>)` | Native Excel date/datetime serial columns (see `util::date::date_to_excel_serial` / `datetime_to_excel_serial`) |
| `Mixed(Vec<CellValue>)` | Heterogeneous column (`Empty`, `Int`, `Float`, `Bool`, `Str`, `Date`, `DateTime`) |

---

## Complete Examples

### 1. Columnar Parallel Write, Streaming Row Write & Native Dates

```rust
use turboxlsx::util::date::{date_to_excel_serial, datetime_to_excel_serial};
use turboxlsx::{
    CellValue, ColumnData, NanPolicy, SheetOptions, StringArena, WorkbookWriter,
};

fn main() -> turboxlsx::Result<()> {
    let mut wb = WorkbookWriter::new(1, false, NanPolicy::Empty)?;

    // Sheet 1: Columnar mode (freeze header + auto-filter + widths + tab color + native dates)
    let opts = SheetOptions {
        freeze_panes: Some((1, 0)),
        auto_filter: true,
        col_widths: vec![(0, 10.0), (1, 14.0), (2, 12.0), (3, 18.0)],
        tab_color: Some("FF1F4E78".into()),
        hidden: false,
    };
    let s0 = wb.add_sheet_with_options(
        "Metrics",
        vec!["id".into(), "day".into(), "score".into(), "city".into()],
        opts,
    )?;
    wb.add_column(s0, ColumnData::Ints(vec![1, 2, 3]), None)?;
    wb.add_column(
        s0,
        ColumnData::Dates(vec![
            Some(date_to_excel_serial(2026, 12, 10)),
            Some(date_to_excel_serial(2026, 12, 11)),
            None,
        ]),
        None,
    )?;
    wb.add_column(s0, ColumnData::Floats(vec![98.5, f64::NAN, 92.25]), None)?;
    let mut cities = StringArena::with_capacity(3, 8);
    cities.push("Shanghai");
    cities.push("Beijing");
    cities.push_none();
    wb.add_column(s0, ColumnData::Strings(cities), None)?;

    // Sheet 2: Streaming row mode (O(1) uncompressed RAM)
    let s1 = wb.add_sheet("Logs", vec!["ts".into(), "msg".into()])?;
    let ts = datetime_to_excel_serial(2026, 12, 10, 9, 30, 0, 0);
    wb.write_row(s1, &[CellValue::DateTime(ts), CellValue::Str("started".into())])?;
    wb.write_row(s1, &[CellValue::DateTime(ts), CellValue::Str("done".into())])?;

    // Write to disk or in-memory Vec<u8> (`wb.save_to_bytes()?`)
    wb.save_to_file("report.xlsx")?;
    Ok(())
}
```

### 2. Lazy Open, Early-Exit Partial Read, Parallel Multi-Sheet & Merged Cells

```rust
use turboxlsx::{ParsedCell, ReadOptions, WorkbookReader};

fn main() -> turboxlsx::Result<()> {
    // 1) Instant lazy open via mmap (<1 ms, does not decompress worksheets)
    let wb = WorkbookReader::open_path("report.xlsx")?;
    println!("Sheets: {:?}", wb.sheet_names());
    println!("States: {:?}", wb.sheet_states());
    println!("Sheet 0 shape: {:?}", wb.sheet_dimension(0)?);
    println!("Sheet 0 headers: {:?}", wb.read_header_strings(0, 0)?);
    println!("Sheet 0 merged cells: {:?}", wb.merged_cells(0)?);

    // 2) Partial read with early-exit + column projection + merged-cell fill
    let opts = ReadOptions {
        start_row: 1,
        end_row: Some(100),
        columns: Some(vec![0, 1, 3]),
        skip_empty: false,
        dates: true,
        fill_merged: true,
    };
    let (rows, _width) = wb.read_all_rows(0, opts)?;
    let sst = wb.sst();
    for row in &rows {
        for cell in &row.cells {
            if let ParsedCell::Sst(idx) = cell {
                let _s: Option<&str> = sst.get(*idx as usize);
            }
        }
    }

    // 3) Parallel multi-sheet read across CPU cores
    let all_indices: Vec<usize> = (0..wb.sheet_count()).collect();
    let all_sheets = wb.read_sheets_parallel(&all_indices, &ReadOptions::default())?;
    println!("Read {} sheets in parallel", all_sheets.len());

    // 4) Constant-memory streaming row-by-row scan
    let mut scanner = wb.open_sheet_scanner(0, ReadOptions::default())?;
    while let Some(row) = scanner.next_row()? {
        let _ = row.row_idx;
    }
    Ok(())
}
```

## License

BSD-3-Clause
