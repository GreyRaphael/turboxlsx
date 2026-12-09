pub mod metadata;
pub mod sheet;
pub mod sst;

use crate::error::{Result, TurboError};
use crate::reader::metadata::{
    parse_date_styles, parse_dimension_hint, parse_workbook_meta, tag_local_name, WorkbookMeta,
};
use crate::reader::sheet::{ParsedCell, ParsedRow, ReadOptions, SheetScanner};
use crate::reader::sst::{parse_shared_strings, SharedStrings};
use crate::zip_io::{IndexedZip, ZipSource};
use memchr::memchr;
use rayon::prelude::*;
use std::io::Read;
use std::path::Path;
use std::sync::{Arc, OnceLock};

/// Lazy, lock-free (after first init) XLSX workbook reader.
pub struct WorkbookReader {
    zip: IndexedZip,
    meta: WorkbookMeta,
    sst: OnceLock<SharedStrings>,
    date_xfs: OnceLock<Arc<[bool]>>,
}

impl WorkbookReader {
    pub fn open_path(path: &Path) -> Result<Self> {
        Self::open_source(ZipSource::from_path(path)?)
    }

    pub fn open_bytes(bytes: Vec<u8>) -> Result<Self> {
        Self::open_source(ZipSource::from_bytes(bytes)?)
    }

    fn open_source(source: ZipSource) -> Result<Self> {
        let zip = IndexedZip::open(source)?;
        let wb_xml = zip.read_entry("xl/workbook.xml")?;
        let rels_xml = zip.read_entry("xl/_rels/workbook.xml.rels").ok();
        let meta = parse_workbook_meta(&wb_xml, rels_xml.as_deref())?;
        Ok(Self {
            zip,
            meta,
            sst: OnceLock::new(),
            date_xfs: OnceLock::new(),
        })
    }

    pub fn sheet_names(&self) -> Vec<&str> {
        self.meta.sheets.iter().map(|s| s.name.as_str()).collect()
    }

    pub fn sheet_states(&self) -> Vec<(&str, &str)> {
        self.meta
            .sheets
            .iter()
            .map(|s| (s.name.as_str(), s.state.as_str()))
            .collect()
    }

    pub fn defined_names(&self) -> &[(String, String)] {
        &self.meta.defined_names
    }

    pub fn sheet_count(&self) -> usize {
        self.meta.sheets.len()
    }

    /// Fast `<dimension ref="..."/>` probe (stops immediately before `<sheetData>`, < 1 ms).
    pub fn sheet_dimension(&self, sheet_idx: usize) -> Result<Option<(usize, usize)>> {
        let len = self.meta.sheets.len();
        let sheet = self
            .meta
            .sheets
            .get(sheet_idx)
            .ok_or_else(|| TurboError::index(format!("Sheet index {sheet_idx} out of range (0..{len})")))?;
        let mut stream = self.zip.open_entry_stream(&sheet.path)?;
        let mut buf = vec![0u8; 8192];
        let mut filled = 0usize;
        let mut pos = 0usize;

        loop {
            if filled == buf.len() {
                buf.resize(buf.len() * 2, 0);
            }
            let n = stream.read(&mut buf[filled..])?;
            if n == 0 {
                return Ok(None);
            }
            filled += n;
            while let Some(lt_rel) = memchr(b'<', &buf[pos..filled]) {
                let lt = pos + lt_rel;
                let Some(gt_rel) = memchr(b'>', &buf[lt + 1..filled]) else {
                    pos = lt;
                    break;
                };
                let tag = &buf[lt + 1..lt + 1 + gt_rel];
                pos = lt + 1 + gt_rel + 1;
                if tag.starts_with(b"/") {
                    continue;
                }
                match tag_local_name(tag) {
                    b"dimension" => return Ok(parse_dimension_hint(tag)),
                    b"sheetData" => return Ok(None),
                    _ => {}
                }
            }
            if filled > 128 * 1024 {
                return Ok(None);
            }
        }
    }

    /// Read a single row (early-exit) and return its cells as strings for header name resolution.
    pub fn read_header_strings(&self, sheet_idx: usize, row_idx: usize) -> Result<Vec<String>> {
        let opts = ReadOptions {
            start_row: row_idx,
            end_row: Some(row_idx + 1),
            columns: None,
            skip_empty: false,
            dates: false,
        };
        let mut scanner = self.open_sheet_scanner(sheet_idx, opts)?;
        let Some(row) = scanner.next_row()? else {
            return Ok(Vec::new());
        };
        let need_sst = row.cells.iter().any(|c| matches!(c, ParsedCell::Sst(_)));
        let sst = if need_sst { Some(self.sst()) } else { None };
        Ok(row
            .cells
            .iter()
            .map(|cell| cell_to_header_string(cell, sst))
            .collect())
    }

    pub fn resolve_sheet_index_by_name(&self, name: &str) -> Result<usize> {
        self.meta
            .sheets
            .iter()
            .position(|s| s.name == name)
            .ok_or_else(|| TurboError::value(format!("Sheet '{name}' not found")))
    }

    pub fn sheet_name(&self, idx: usize) -> Result<&str> {
        let len = self.meta.sheets.len();
        self.meta
            .sheets
            .get(idx)
            .map(|s| s.name.as_str())
            .ok_or_else(|| TurboError::index(format!("Sheet index {idx} out of range (0..{len})")))
    }

    pub fn sst(&self) -> &SharedStrings {
        self.sst.get_or_init(|| {
            let path = self
                .meta
                .sst_path
                .as_deref()
                .unwrap_or("xl/sharedStrings.xml");
            match self.zip.read_entry(path) {
                Ok(bytes) => parse_shared_strings(&bytes),
                Err(_) => SharedStrings::default(),
            }
        })
    }

    pub fn date_xfs(&self) -> Arc<[bool]> {
        Arc::clone(self.date_xfs.get_or_init(|| {
            let path = self
                .meta
                .styles_path
                .as_deref()
                .unwrap_or("xl/styles.xml");
            match self.zip.read_entry(path) {
                Ok(bytes) => Arc::from(parse_date_styles(&bytes)),
                Err(_) => Arc::from([]),
            }
        }))
    }

    pub fn open_sheet_scanner(&self, sheet_idx: usize, opts: ReadOptions) -> Result<SheetScanner> {
        let len = self.meta.sheets.len();
        let sheet = self
            .meta
            .sheets
            .get(sheet_idx)
            .ok_or_else(|| TurboError::index(format!("Sheet index {sheet_idx} out of range (0..{len})")))?;
        let date_xfs = if opts.dates {
            self.date_xfs()
        } else {
            Arc::from([])
        };
        let stream = self.zip.open_entry_stream(&sheet.path)?;
        Ok(SheetScanner::new(stream, date_xfs, self.meta.is_1904, opts))
    }

    /// Read all rows matching `opts`, filling missing sparse intermediate rows when `skip_empty == false`.
    pub fn read_all_rows(&self, sheet_idx: usize, opts: ReadOptions) -> Result<(Vec<ParsedRow>, usize)> {
        let skip_empty = opts.skip_empty;
        let start_row = opts.start_row;
        let fixed_width = opts.columns.as_ref().map(Vec::len);
        let mut scanner = self.open_sheet_scanner(sheet_idx, opts)?;
        let mut rows = Vec::new();
        let mut max_col = fixed_width.unwrap_or(0);
        let mut expected_row = start_row;

        while let Some(row) = scanner.next_row()? {
            if !skip_empty {
                while expected_row < row.row_idx {
                    rows.push(ParsedRow {
                        row_idx: expected_row,
                        cells: Vec::new(),
                    });
                    expected_row += 1;
                }
            }
            if fixed_width.is_none() && row.cells.len() > max_col {
                max_col = row.cells.len();
            }
            expected_row = row.row_idx + 1;
            rows.push(row);
        }

        // Pad rows to rectangular width
        if max_col > 0 {
            for row in &mut rows {
                if row.cells.len() < max_col {
                    row.cells.resize(max_col, ParsedCell::Empty);
                }
            }
        }
        Ok((rows, max_col))
    }

    /// Decompress and parse multiple sheets in parallel across CPU cores via `rayon`.
    pub fn read_sheets_parallel(
        &self,
        sheet_indices: &[usize],
        opts: &ReadOptions,
    ) -> Result<Vec<(String, Vec<ParsedRow>, usize)>> {
        if opts.dates {
            let _ = self.date_xfs();
        }
        let results = if sheet_indices.len() > 1 {
            sheet_indices
                .par_iter()
                .map(|&idx| {
                    let name = self.sheet_name(idx)?.to_owned();
                    let (rows, width) = self.read_all_rows(idx, opts.clone())?;
                    Ok((name, rows, width))
                })
                .collect::<Result<Vec<_>>>()?
        } else {
            sheet_indices
                .iter()
                .map(|&idx| {
                    let name = self.sheet_name(idx)?.to_owned();
                    let (rows, width) = self.read_all_rows(idx, opts.clone())?;
                    Ok((name, rows, width))
                })
                .collect::<Result<Vec<_>>>()?
        };
        if results.iter().any(|(_, rows, _)| {
            rows.iter()
                .any(|r| r.cells.iter().any(|c| matches!(c, ParsedCell::Sst(_))))
        }) {
            let _ = self.sst();
        }
        Ok(results)
    }
}

pub fn cell_to_header_string(cell: &ParsedCell, sst: Option<&SharedStrings>) -> String {
    match cell {
        ParsedCell::Empty => String::new(),
        ParsedCell::Str(s) => s.clone(),
        ParsedCell::Sst(si) => sst
            .and_then(|table| table.get(*si as usize))
            .unwrap_or("")
            .to_owned(),
        ParsedCell::Int(v) => v.to_string(),
        ParsedCell::Float(v) => v.to_string(),
        ParsedCell::Bool(b) => b.to_string(),
        ParsedCell::Date(dt) => {
            let mut s = String::with_capacity(26);
            dt.format_iso(&mut s);
            s
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::writer::column::{ColumnData, StringArena};
    use crate::writer::xml_gen::NanPolicy;
    use crate::writer::WorkbookWriter;

    #[test]
    fn test_roundtrip_write_and_read_with_projection_and_early_stop() {
        let mut wb = WorkbookWriter::new(1, true, NanPolicy::Empty).unwrap();
        let s0 = wb
            .add_sheet("Sales", vec!["id".into(), "price".into(), "ok".into(), "city".into()])
            .unwrap();
        wb.add_column(s0, ColumnData::Ints(vec![10, 20, 30, 40]), None)
            .unwrap();
        wb.add_column(s0, ColumnData::Floats(vec![1.25, f64::NAN, 3.5, 4.0]), None)
            .unwrap();
        wb.add_column(s0, ColumnData::Bools(vec![true, false, true, false]), None)
            .unwrap();
        let mut arena = StringArena::with_capacity(4, 8);
        arena.push("Shanghai");
        arena.push("Beijing");
        arena.push("Shanghai");
        arena.push_none();
        wb.add_column(s0, ColumnData::Strings(arena), None).unwrap();

        let bytes = wb.save_to_bytes().unwrap();
        let reader = WorkbookReader::open_bytes(bytes).unwrap();
        assert_eq!(reader.sheet_names(), vec!["Sales"]);

        // Read rows [1, 3) with columns [0, 3]
        let opts = ReadOptions {
            start_row: 1,
            end_row: Some(3),
            columns: Some(vec![0, 3]),
            skip_empty: false,
            dates: true,
        };
        let (rows, width) = reader.read_all_rows(0, opts).unwrap();
        assert_eq!(width, 2);
        assert_eq!(rows.len(), 2);
        assert!(matches!(rows[0].cells[0], ParsedCell::Int(10)));
        if let ParsedCell::Sst(idx) = rows[0].cells[1] {
            assert_eq!(reader.sst().get(idx as usize), Some("Shanghai"));
        } else {
            panic!("Expected SST cell");
        }
        assert!(matches!(rows[1].cells[0], ParsedCell::Int(20)));
        if let ParsedCell::Sst(idx) = rows[1].cells[1] {
            assert_eq!(reader.sst().get(idx as usize), Some("Beijing"));
        } else {
            panic!("Expected SST cell");
        }
    }
}
