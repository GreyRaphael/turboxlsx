# turboxlsx

Ultra-fast, pure-Rust `.xlsx` reader and writer built on `rawzip`, `flate2` (`zlib-rs` SIMD), `rayon`, `memchr`, `itoa`, `zmij`, `fast-float2`, and `memmap2`.

> Looking for Python bindings (`pip install turboxlsx`)? See the [Python documentation](https://github.com/GreyRaphael/turboxlsx/blob/main/README.md) ([English](https://github.com/GreyRaphael/turboxlsx/blob/main/README-en.md)).

## Features

- **Zero C dependencies**: 100% pure Rust with SIMD acceleration (`zlib-rs`, `memchr`, `crc32fast`, `zmij`) across x86_64 and aarch64 (Linux, macOS, Windows).
- **Ultra-fast Writing**:
  - Compact Structure-of-Arrays (`ColumnData`) columnar storage + contiguous `StringArena`.
  - Zero-allocation XML byte serialization (`itoa` + `zmij` + `memchr` escaping).
  - Constant `O(1)` RAM streaming row writer (`WorkbookWriter::write_row`).
  - Automatic multi-sheet `rayon` parallel XML generation & Deflate compression.
  - Zero-overhead sheet options: `freeze_panes`, `auto_filter`, `col_widths`, `hidden`, `tab_color`, and optional native Excel dates.
- **Ultra-fast Reading**:
  - Instant lazy open (`<1 ms`): `sheet_names()`, `sheet_states()`, `defined_names()`, `sheet_dimension()`.
  - Streaming byte-level XML scanner (`SheetScanner`) with early-exit `start_row..end_row` slicing and `columns` projection.
  - Multi-sheet `rayon` parallel reading (`read_sheets_parallel`).
  - Contiguous `SharedStrings` arena, Excel 1900/1904 date detection (`dates: true/false`), and merged-cell inspection/auto-fill (`merged_cells` / `fill_merged`).

## Installation

```bash
cargo add turboxlsx
```

By default, `turboxlsx` has **zero Python/PyO3 dependencies** (`default = []`).

## Quick Start

### 1. Columnar & Streaming Write

```rust
use turboxlsx::{
    CellValue, ColumnData, NanPolicy, SheetOptions, StringArena, WorkbookWriter,
};

fn main() -> turboxlsx::Result<()> {
    let mut wb = WorkbookWriter::new(1, false, NanPolicy::Empty)?;

    // Sheet 1: Columnar mode (multi-sheet parallel compression)
    let opts = SheetOptions {
        freeze_panes: Some((1, 0)),
        auto_filter: true,
        col_widths: vec![(0, 12.0), (1, 16.0), (2, 20.0)],
        tab_color: Some("FF1F4E78".into()),
        hidden: false,
    };
    let s0 = wb.add_sheet_with_options(
        "Metrics",
        vec!["id".into(), "score".into(), "city".into()],
        opts,
    )?;
    wb.add_column(s0, ColumnData::Ints(vec![1, 2, 3]), None)?;
    wb.add_column(s0, ColumnData::Floats(vec![98.5, f64::NAN, 92.25]), None)?;
    let mut cities = StringArena::with_capacity(3, 8);
    cities.push("Shanghai");
    cities.push("Beijing");
    cities.push_none();
    wb.add_column(s0, ColumnData::Strings(cities), None)?;

    // Sheet 2: Streaming row mode (O(1) uncompressed RAM)
    let s1 = wb.add_sheet("Logs", vec!["step".into(), "msg".into()])?;
    wb.write_row(s1, &[CellValue::Int(1), CellValue::Str("started".into())])?;
    wb.write_row(s1, &[CellValue::Int(2), CellValue::Str("done".into())])?;

    // Write to disk or in-memory Vec<u8> (`wb.save_to_bytes()?`)
    wb.save_to_file("report.xlsx")?;
    Ok(())
}
```

### 2. Lazy Open, Early-Exit Partial Read, Parallel Multi-Sheet & Merged Cells

```rust
use turboxlsx::{ParsedCell, ReadOptions, WorkbookReader};

fn main() -> turboxlsx::Result<()> {
    // Instant lazy open via mmap (<1 ms, does not decompress worksheets)
    let wb = WorkbookReader::open_path("report.xlsx")?;
    println!("Sheets: {:?}", wb.sheet_names());
    println!("Sheet 0 shape: {:?}", wb.sheet_dimension(0)?);

    // Partial read with early-exit + column projection + merged-cell fill
    let opts = ReadOptions {
        start_row: 1,
        end_row: Some(100),
        columns: Some(vec![0, 2]),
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

    // Parallel multi-sheet read across CPU cores
    let all_indices: Vec<usize> = (0..wb.sheet_count()).collect();
    let all_sheets = wb.read_sheets_parallel(&all_indices, &ReadOptions::default())?;
    println!("Read {} sheets in parallel", all_sheets.len());

    // Constant-memory streaming row-by-row scan
    let mut scanner = wb.open_sheet_scanner(0, ReadOptions::default())?;
    while let Some(row) = scanner.next_row()? {
        let _ = row.row_idx;
    }
    Ok(())
}
```

## License

BSD-3-Clause
