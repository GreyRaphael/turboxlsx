pub mod column;
pub mod metadata;
pub mod xml_gen;

use crate::error::{Result, TurboError};
use crate::util::cell_ref::validate_sheet_name;
use crate::writer::column::ColumnData;
use crate::writer::metadata::{
    build_content_types, build_root_rels, build_shared_strings, build_styles, build_workbook,
    build_workbook_rels,
};
use crate::writer::xml_gen::{
    serialize_columnar_sheet, NanPolicy, SheetOptions, SstBuilder, StreamingSheetState,
};
use crate::zip_io::{write_zip_to_file, write_zip_to_vec, CompressedEntry};
use rayon::prelude::*;
use std::path::Path;

pub enum SheetMode {
    Unset,
    Columnar(Vec<ColumnData>),
    Streaming(Box<StreamingSheetState>),
}

pub struct SheetBuilder {
    pub name: String,
    pub headers: Vec<String>,
    pub options: SheetOptions,
    pub mode: SheetMode,
}

impl SheetBuilder {
    pub fn new(name: String, headers: Vec<String>, options: SheetOptions) -> Self {
        Self {
            name,
            headers,
            options,
            mode: SheetMode::Unset,
        }
    }

    pub fn ensure_columnar(&mut self) -> Result<&mut Vec<ColumnData>> {
        if matches!(self.mode, SheetMode::Unset) {
            self.mode = SheetMode::Columnar(Vec::new());
        }
        match &mut self.mode {
            SheetMode::Columnar(cols) => Ok(cols),
            SheetMode::Streaming(_) => Err(TurboError::value(format!(
                "Sheet '{}' is already in streaming row mode; cannot mix with columnar writes",
                self.name
            ))),
            SheetMode::Unset => unreachable!(),
        }
    }

    pub fn ensure_streaming(
        &mut self,
        level: u32,
        nan_policy: NanPolicy,
        sst: Option<&mut SstBuilder>,
    ) -> Result<&mut StreamingSheetState> {
        if matches!(self.mode, SheetMode::Unset) {
            let state = StreamingSheetState::new(level, nan_policy, &self.options, &self.headers, sst)?;
            self.mode = SheetMode::Streaming(Box::new(state));
        }
        match &mut self.mode {
            SheetMode::Streaming(s) => Ok(s),
            SheetMode::Columnar(_) => Err(TurboError::value(format!(
                "Sheet '{}' is already in columnar mode; cannot mix with streaming row writes",
                self.name
            ))),
            SheetMode::Unset => unreachable!(),
        }
    }
}

pub struct WorkbookWriter {
    pub sheets: Vec<SheetBuilder>,
    pub compression_level: u32,
    pub shared_strings: bool,
    pub native_dates: bool,
    pub nan_policy: NanPolicy,
    pub sst: Option<SstBuilder>,
    pub finished: bool,
}

impl WorkbookWriter {
    pub fn new(compression_level: u32, shared_strings: bool, nan_policy: NanPolicy) -> Result<Self> {
        Self::with_options(compression_level, shared_strings, false, nan_policy)
    }

    pub fn with_options(
        compression_level: u32,
        shared_strings: bool,
        native_dates: bool,
        nan_policy: NanPolicy,
    ) -> Result<Self> {
        if compression_level > 9 {
            return Err(TurboError::value(
                "compression_level must be between 0 and 9",
            ));
        }
        Ok(Self {
            sheets: Vec::new(),
            compression_level,
            shared_strings,
            native_dates,
            nan_policy,
            sst: shared_strings.then(SstBuilder::default),
            finished: false,
        })
    }

    pub fn add_sheet(&mut self, name: &str, headers: Vec<String>) -> Result<usize> {
        self.add_sheet_with_options(name, headers, SheetOptions::default())
    }

    pub fn add_sheet_with_options(
        &mut self,
        name: &str,
        headers: Vec<String>,
        options: SheetOptions,
    ) -> Result<usize> {
        self.check_open()?;
        validate_sheet_name(name)?;
        if self.sheets.iter().any(|s| s.name.eq_ignore_ascii_case(name)) {
            return Err(TurboError::value(format!("Duplicate sheet name: '{name}'")));
        }
        let idx = self.sheets.len();
        self.sheets
            .push(SheetBuilder::new(name.to_owned(), headers, options));
        Ok(idx)
    }

    pub fn add_column(&mut self, sheet_idx: usize, col: ColumnData, header: Option<String>) -> Result<()> {
        self.check_open()?;
        let sheet = self.sheet_mut(sheet_idx)?;
        if let Some(h) = header {
            // Pad missing earlier headers if user names a later column
            let target_col = match &sheet.mode {
                SheetMode::Columnar(c) => c.len(),
                SheetMode::Unset => 0,
                SheetMode::Streaming(_) => 0,
            };
            if sheet.headers.len() < target_col {
                sheet.headers.resize(target_col, String::new());
            }
            if sheet.headers.len() == target_col {
                sheet.headers.push(h);
            } else {
                sheet.headers[target_col] = h;
            }
        }
        sheet.ensure_columnar()?.push(col);
        Ok(())
    }

    /// Append a single row in streaming mode (O(1) uncompressed RAM).
    pub fn write_row(&mut self, sheet_idx: usize, cells: &[crate::writer::column::CellValue]) -> Result<()> {
        self.check_open()?;
        let level = self.compression_level;
        let nan_policy = self.nan_policy;
        let WorkbookWriter {
            ref mut sheets,
            ref mut sst,
            ..
        } = *self;
        let len = sheets.len();
        let sheet = sheets
            .get_mut(sheet_idx)
            .ok_or_else(|| TurboError::index(format!("Sheet index {sheet_idx} out of range (0..{len})")))?;
        let state = sheet.ensure_streaming(level, nan_policy, sst.as_mut())?;
        state.write_row_values(cells, sst.as_mut())
    }

    pub fn sheet_mut(&mut self, idx: usize) -> Result<&mut SheetBuilder> {
        let len = self.sheets.len();
        self.sheets
            .get_mut(idx)
            .ok_or_else(|| TurboError::index(format!("Sheet index {idx} out of range (0..{len})")))
    }

    pub fn check_open(&self) -> Result<()> {
        if self.finished {
            return Err(TurboError::value("Workbook has already been saved/closed"));
        }
        Ok(())
    }

    /// Finalize all sheets (using rayon parallelism for multi-sheet columnar builds) and assemble entries.
    fn build_entries(&mut self) -> Result<Vec<CompressedEntry>> {
        self.check_open()?;
        if self.sheets.is_empty() {
            return Err(TurboError::value(
                "Cannot save an empty workbook with no sheets",
            ));
        }
        self.finished = true;

        let level = self.compression_level;
        let nan_policy = self.nan_policy;
        let sheets = std::mem::take(&mut self.sheets);
        let sheet_meta: Vec<(String, bool)> = sheets
            .iter()
            .map(|s| (s.name.clone(), s.options.hidden))
            .collect();
        let sheet_count = sheets.len();

        let sheet_entries: Vec<CompressedEntry> = if self.shared_strings {
            let sst = self.sst.get_or_insert_with(SstBuilder::default);
            sheets
                .into_iter()
                .enumerate()
                .map(|(i, sheet)| {
                    let path = format!("xl/worksheets/sheet{}.xml", i + 1);
                    match sheet.mode {
                        SheetMode::Streaming(state) => state.finish(path),
                        SheetMode::Columnar(cols) => serialize_columnar_sheet(
                            path,
                            &sheet.headers,
                            &cols,
                            &sheet.options,
                            level,
                            nan_policy,
                            Some(sst),
                        ),
                        SheetMode::Unset => serialize_columnar_sheet(
                            path,
                            &sheet.headers,
                            &[],
                            &sheet.options,
                            level,
                            nan_policy,
                            Some(sst),
                        ),
                    }
                })
                .collect::<Result<Vec<_>>>()?
        } else if sheet_count > 1 {
            // Multi-sheet parallel XML generation + zlib-rs compression!
            sheets
                .into_par_iter()
                .enumerate()
                .map(|(i, sheet)| {
                    let path = format!("xl/worksheets/sheet{}.xml", i + 1);
                    match sheet.mode {
                        SheetMode::Streaming(state) => state.finish(path),
                        SheetMode::Columnar(cols) => serialize_columnar_sheet(
                            path,
                            &sheet.headers,
                            &cols,
                            &sheet.options,
                            level,
                            nan_policy,
                            None,
                        ),
                        SheetMode::Unset => serialize_columnar_sheet(
                            path,
                            &sheet.headers,
                            &[],
                            &sheet.options,
                            level,
                            nan_policy,
                            None,
                        ),
                    }
                })
                .collect::<Result<Vec<_>>>()?
        } else {
            let sheet = sheets.into_iter().next().unwrap();
            let path = "xl/worksheets/sheet1.xml".to_owned();
            let entry = match sheet.mode {
                SheetMode::Streaming(state) => state.finish(path)?,
                SheetMode::Columnar(cols) => serialize_columnar_sheet(
                    path,
                    &sheet.headers,
                    &cols,
                    &sheet.options,
                    level,
                    nan_policy,
                    None,
                )?,
                SheetMode::Unset => serialize_columnar_sheet(
                    path,
                    &sheet.headers,
                    &[],
                    &sheet.options,
                    level,
                    nan_policy,
                    None,
                )?,
            };
            vec![entry]
        };

        let has_sst = self.sst.as_ref().is_some_and(|s| !s.is_empty());
        let meta_refs: Vec<(&str, bool)> = sheet_meta
            .iter()
            .map(|(n, h)| (n.as_str(), *h))
            .collect();

        let mut entries = Vec::with_capacity(5 + usize::from(has_sst) + sheet_count);
        entries.push(CompressedEntry::from_raw(
            "[Content_Types].xml",
            &build_content_types(sheet_count, has_sst),
            level,
        )?);
        entries.push(CompressedEntry::from_raw(
            "_rels/.rels",
            build_root_rels(),
            level,
        )?);
        entries.push(CompressedEntry::from_raw(
            "xl/workbook.xml",
            &build_workbook(&meta_refs),
            level,
        )?);
        entries.push(CompressedEntry::from_raw(
            "xl/styles.xml",
            build_styles(),
            level,
        )?);
        entries.push(CompressedEntry::from_raw(
            "xl/_rels/workbook.xml.rels",
            &build_workbook_rels(sheet_count, has_sst),
            level,
        )?);
        if has_sst {
            let sst = self.sst.as_ref().unwrap();
            entries.push(CompressedEntry::from_raw(
                "xl/sharedStrings.xml",
                &build_shared_strings(sst.strings(), sst.total_count()),
                level,
            )?);
        }
        entries.extend(sheet_entries);
        Ok(entries)
    }

    pub fn save_to_file(&mut self, path: impl AsRef<Path>) -> Result<()> {
        let entries = self.build_entries()?;
        write_zip_to_file(path.as_ref(), &entries)
    }

    pub fn save_to_bytes(&mut self) -> Result<Vec<u8>> {
        let entries = self.build_entries()?;
        write_zip_to_vec(&entries)
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::writer::column::{CellValue, StringArena};
    use crate::zip_io::{IndexedZip, ZipSource};

    #[test]
    fn test_write_columnar_and_streaming_multi_sheet() {
        let mut wb = WorkbookWriter::new(1, false, NanPolicy::Empty).unwrap();
        let s0 = wb
            .add_sheet("Metrics", vec!["id".into(), "val".into(), "ok".into(), "tag".into()])
            .unwrap();
        wb.add_column(s0, ColumnData::Ints(vec![1, 2, 3]), None).unwrap();
        wb.add_column(s0, ColumnData::Floats(vec![1.5, f64::NAN, 3.25]), None)
            .unwrap();
        wb.add_column(s0, ColumnData::Bools(vec![true, false, true]), None)
            .unwrap();
        let mut arena = StringArena::with_capacity(3, 8);
        arena.push("a < b");
        arena.push_none();
        arena.push(" padded ");
        wb.add_column(s0, ColumnData::Strings(arena), None).unwrap();

        let s1 = wb.add_sheet("Logs", vec!["msg".into()]).unwrap();
        let stream = wb.sheets[s1].ensure_streaming(1, NanPolicy::Empty, None).unwrap();
        stream
            .write_row_values(&[CellValue::Str("hello".into())], None)
            .unwrap();

        let bytes = wb.save_to_bytes().unwrap();
        let zip = IndexedZip::open(ZipSource::from_bytes(bytes).unwrap()).unwrap();

        assert!(zip.contains("[Content_Types].xml"));
        assert!(zip.contains("xl/styles.xml"));
        let sheet1 = String::from_utf8(zip.read_entry("xl/worksheets/sheet1.xml").unwrap()).unwrap();
        assert!(sheet1.contains(r#"<c r="A1" t="inlineStr"><is><t>id</t></is></c>"#));
        assert!(sheet1.contains(r#"<c r="B2"><v>1.5</v></c>"#));
        assert!(!sheet1.contains("NaN"));
        assert!(sheet1.contains(r#"<c r="D2" t="inlineStr"><is><t>a &lt; b</t></is></c>"#));
        assert!(sheet1.contains(r#"<c r="D4" t="inlineStr"><is><t xml:space="preserve"> padded </t></is></c>"#));

        let sheet2 = String::from_utf8(zip.read_entry("xl/worksheets/sheet2.xml").unwrap()).unwrap();
        assert!(sheet2.contains(r#"<c r="A2" t="inlineStr"><is><t>hello</t></is></c>"#));
    }

    #[test]
    fn test_cannot_mix_sheet_modes() {
        let mut wb = WorkbookWriter::new(1, false, NanPolicy::Empty).unwrap();
        let s0 = wb.add_sheet("S1", vec![]).unwrap();
        wb.add_column(s0, ColumnData::Ints(vec![1]), None).unwrap();
        assert!(wb.sheets[s0].ensure_streaming(1, NanPolicy::Empty, None).is_err());
    }

    #[test]
    fn test_headers_more_than_columns_no_panic() {
        let mut wb = WorkbookWriter::new(1, false, NanPolicy::Empty).unwrap();
        wb.add_sheet("S1", vec!["a".into(), "b".into(), "c".into()]).unwrap();
        let bytes = wb.save_to_bytes().unwrap();
        let zip = IndexedZip::open(ZipSource::from_bytes(bytes).unwrap()).unwrap();
        let xml = String::from_utf8(zip.read_entry("xl/worksheets/sheet1.xml").unwrap()).unwrap();
        assert!(xml.contains(r#"<c r="C1" t="inlineStr"><is><t>c</t></is></c>"#));
    }
}
