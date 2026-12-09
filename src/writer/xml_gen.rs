use crate::error::{Result, TurboError};
use crate::util::cell_ref::{col_to_letters_buf, precompute_col_letters, MAX_COLS, MAX_ROWS};
use crate::util::xml_escape::{needs_preserve_space, write_xml_text_escaped};
use crate::writer::column::{CellValue, ColumnData};
use crate::zip_io::{CompressedEntry, StreamingCompressor};
use ahash::AHashMap;

pub const FLUSH_THRESHOLD: usize = 128 * 1024;

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum NanPolicy {
    Empty,
    Error,
}

/// Deduplicated shared string table builder (used when `shared_strings=True`).
#[derive(Default)]
pub struct SstBuilder {
    map: AHashMap<String, u32>,
    strings: Vec<String>,
    total_count: usize,
}

impl SstBuilder {
    pub fn intern(&mut self, s: &str) -> u32 {
        self.total_count += 1;
        if let Some(&idx) = self.map.get(s) {
            return idx;
        }
        let idx = self.strings.len() as u32;
        self.strings.push(s.to_owned());
        self.map.insert(s.to_owned(), idx);
        idx
    }

    pub fn strings(&self) -> &[String] {
        &self.strings
    }

    pub fn total_count(&self) -> usize {
        self.total_count
    }

    pub fn is_empty(&self) -> bool {
        self.strings.is_empty()
    }
}

#[derive(Debug, Clone, Default)]
pub struct SheetOptions {
    pub freeze_panes: Option<(usize, usize)>,
    pub auto_filter: bool,
    pub col_widths: Vec<(usize, f64)>, // 0-based col -> width
    pub hidden: bool,
    pub tab_color: Option<String>, // normalized 8-hex ARGB e.g. "FFFF0000"
}

/// Normalize `"#RRGGBB"` / `"RRGGBB"` / `"AARRGGBB"` into uppercase 8-hex ARGB.
pub fn normalize_tab_color(raw: &str) -> Result<String> {
    let hex = raw.trim().trim_start_matches('#');
    if !hex.bytes().all(|b| b.is_ascii_hexdigit()) {
        return Err(TurboError::value(format!("Invalid hex tab_color: '{raw}'")));
    }
    match hex.len() {
        6 => Ok(format!("FF{}", hex.to_ascii_uppercase())),
        8 => Ok(hex.to_ascii_uppercase()),
        _ => Err(TurboError::value(format!(
            "tab_color must be 6-digit RGB or 8-digit ARGB hex, got '{raw}'"
        ))),
    }
}

#[inline]
pub fn write_sheet_header(
    buf: &mut Vec<u8>,
    opts: &SheetOptions,
    dimension: Option<(usize, usize)>, // (total_rows, total_cols)
) {
    buf.extend_from_slice(
        br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">"#,
    );
    let mut int_buf = itoa::Buffer::new();
    let mut flt_buf = zmij::Buffer::new();

    if let Some(ref argb) = opts.tab_color {
        buf.extend_from_slice(br#"<sheetPr><tabColor rgb=""#);
        buf.extend_from_slice(argb.as_bytes());
        buf.extend_from_slice(br#""/></sheetPr>"#);
    }

    if let Some((rows, cols)) = dimension {
        if rows > 0 && cols > 0 {
            let (col_b, start) = col_to_letters_buf(cols - 1);
            buf.extend_from_slice(br#"<dimension ref="A1:"#);
            buf.extend_from_slice(&col_b[start..]);
            buf.extend_from_slice(int_buf.format(rows).as_bytes());
            buf.extend_from_slice(br#""/>"#);
        }
    }

    if let Some((freeze_rows, freeze_cols)) = opts.freeze_panes {
        if freeze_rows > 0 || freeze_cols > 0 {
            let (col_b, start) = col_to_letters_buf(freeze_cols);
            let active_pane = match (freeze_rows > 0, freeze_cols > 0) {
                (true, true) => &b"bottomRight"[..],
                (true, false) => &b"bottomLeft"[..],
                (false, true) => &b"topRight"[..],
                (false, false) => unreachable!(),
            };
            buf.extend_from_slice(
                br#"<sheetViews><sheetView workbookViewId="0"><pane"#,
            );
            if freeze_cols > 0 {
                buf.extend_from_slice(br#" xSplit=""#);
                buf.extend_from_slice(int_buf.format(freeze_cols).as_bytes());
                buf.push(b'"');
            }
            if freeze_rows > 0 {
                buf.extend_from_slice(br#" ySplit=""#);
                buf.extend_from_slice(int_buf.format(freeze_rows).as_bytes());
                buf.push(b'"');
            }
            buf.extend_from_slice(br#" topLeftCell=""#);
            buf.extend_from_slice(&col_b[start..]);
            buf.extend_from_slice(int_buf.format(freeze_rows + 1).as_bytes());
            buf.extend_from_slice(br#"" activePane=""#);
            buf.extend_from_slice(active_pane);
            buf.extend_from_slice(br#"" state="frozen"/></sheetView></sheetViews>"#);
        }
    }

    if !opts.col_widths.is_empty() {
        buf.extend_from_slice(b"<cols>");
        for &(col_idx, width) in &opts.col_widths {
            if width.is_finite() && width > 0.0 {
                let c1 = col_idx + 1;
                let c_str = int_buf.format(c1).as_bytes();
                buf.extend_from_slice(br#"<col min=""#);
                buf.extend_from_slice(c_str);
                buf.extend_from_slice(br#"" max=""#);
                buf.extend_from_slice(c_str);
                buf.extend_from_slice(br#"" width=""#);
                buf.extend_from_slice(flt_buf.format_finite(width).as_bytes());
                buf.extend_from_slice(br#"" customWidth="1"/>"#);
            }
        }
        buf.extend_from_slice(b"</cols>");
    }

    buf.extend_from_slice(b"<sheetData>");
}

#[inline]
pub fn write_sheet_footer(buf: &mut Vec<u8>, auto_filter: bool, total_rows: usize, total_cols: usize) {
    buf.extend_from_slice(b"</sheetData>");
    if auto_filter && total_rows > 0 && total_cols > 0 {
        let (col_b, start) = col_to_letters_buf(total_cols - 1);
        let mut int_buf = itoa::Buffer::new();
        buf.extend_from_slice(br#"<autoFilter ref="A1:"#);
        buf.extend_from_slice(&col_b[start..]);
        buf.extend_from_slice(int_buf.format(total_rows).as_bytes());
        buf.extend_from_slice(br#""/>"#);
    }
    buf.extend_from_slice(b"</worksheet>");
}

#[inline]
pub fn write_cell_date_serial(
    buf: &mut Vec<u8>,
    col_letters: &[u8],
    row_str: &[u8],
    serial: i64,
    int_buf: &mut itoa::Buffer,
) {
    buf.extend_from_slice(b"<c r=\"");
    buf.extend_from_slice(col_letters);
    buf.extend_from_slice(row_str);
    buf.extend_from_slice(b"\" s=\"1\"><v>");
    buf.extend_from_slice(int_buf.format(serial).as_bytes());
    buf.extend_from_slice(b"</v></c>");
}

#[inline]
pub fn write_cell_datetime_serial(
    buf: &mut Vec<u8>,
    col_letters: &[u8],
    row_str: &[u8],
    serial: f64,
    flt_buf: &mut zmij::Buffer,
) {
    buf.extend_from_slice(b"<c r=\"");
    buf.extend_from_slice(col_letters);
    buf.extend_from_slice(row_str);
    buf.extend_from_slice(b"\" s=\"2\"><v>");
    buf.extend_from_slice(flt_buf.format_finite(serial).as_bytes());
    buf.extend_from_slice(b"</v></c>");
}

#[inline]
pub fn write_cell_int(
    buf: &mut Vec<u8>,
    col_letters: &[u8],
    row_str: &[u8],
    v: i64,
    int_buf: &mut itoa::Buffer,
) {
    buf.extend_from_slice(b"<c r=\"");
    buf.extend_from_slice(col_letters);
    buf.extend_from_slice(row_str);
    buf.extend_from_slice(b"\"><v>");
    buf.extend_from_slice(int_buf.format(v).as_bytes());
    buf.extend_from_slice(b"</v></c>");
}

#[inline]
pub fn write_cell_float(
    buf: &mut Vec<u8>,
    col_letters: &[u8],
    row_str: &[u8],
    v: f64,
    flt_buf: &mut zmij::Buffer,
    nan_policy: NanPolicy,
) -> Result<()> {
    if !v.is_finite() {
        return match nan_policy {
            NanPolicy::Empty => Ok(()),
            NanPolicy::Error => Err(TurboError::value(format!(
                "Cannot write non-finite float ({v}) when nan_policy='error'"
            ))),
        };
    }
    buf.extend_from_slice(b"<c r=\"");
    buf.extend_from_slice(col_letters);
    buf.extend_from_slice(row_str);
    buf.extend_from_slice(b"\"><v>");
    buf.extend_from_slice(flt_buf.format_finite(v).as_bytes());
    buf.extend_from_slice(b"</v></c>");
    Ok(())
}

#[inline]
pub fn write_cell_bool(buf: &mut Vec<u8>, col_letters: &[u8], row_str: &[u8], v: bool) {
    buf.extend_from_slice(b"<c r=\"");
    buf.extend_from_slice(col_letters);
    buf.extend_from_slice(row_str);
    if v {
        buf.extend_from_slice(b"\" t=\"b\"><v>1</v></c>");
    } else {
        buf.extend_from_slice(b"\" t=\"b\"><v>0</v></c>");
    }
}

#[inline]
pub fn write_cell_inline_str(buf: &mut Vec<u8>, col_letters: &[u8], row_str: &[u8], s: &str) {
    buf.extend_from_slice(b"<c r=\"");
    buf.extend_from_slice(col_letters);
    buf.extend_from_slice(row_str);
    if needs_preserve_space(s) {
        buf.extend_from_slice(b"\" t=\"inlineStr\"><is><t xml:space=\"preserve\">");
    } else {
        buf.extend_from_slice(b"\" t=\"inlineStr\"><is><t>");
    }
    write_xml_text_escaped(buf, s);
    buf.extend_from_slice(b"</t></is></c>");
}

#[inline]
pub fn write_cell_shared_str(
    buf: &mut Vec<u8>,
    col_letters: &[u8],
    row_str: &[u8],
    sst_idx: u32,
    int_buf: &mut itoa::Buffer,
) {
    buf.extend_from_slice(b"<c r=\"");
    buf.extend_from_slice(col_letters);
    buf.extend_from_slice(row_str);
    buf.extend_from_slice(b"\" t=\"s\"><v>");
    buf.extend_from_slice(int_buf.format(sst_idx).as_bytes());
    buf.extend_from_slice(b"</v></c>");
}

#[inline]
pub fn write_cell_str(
    buf: &mut Vec<u8>,
    col_letters: &[u8],
    row_str: &[u8],
    s: &str,
    sst: Option<&mut SstBuilder>,
    int_buf: &mut itoa::Buffer,
) {
    if let Some(sst) = sst {
        let idx = sst.intern(s);
        write_cell_shared_str(buf, col_letters, row_str, idx, int_buf);
    } else {
        write_cell_inline_str(buf, col_letters, row_str, s);
    }
}

/// Streaming row-oriented XML + Deflate sheet writer with O(1) uncompressed memory.
pub struct StreamingSheetState {
    compressor: StreamingCompressor,
    buf: Vec<u8>,
    next_row: usize, // 1-based Excel row number
    max_cols_written: usize,
    col_letters: Vec<Box<[u8]>>,
    nan_policy: NanPolicy,
    auto_filter: bool,
}

impl StreamingSheetState {
    pub fn new(
        level: u32,
        nan_policy: NanPolicy,
        opts: &SheetOptions,
        headers: &[String],
        sst: Option<&mut SstBuilder>,
    ) -> Result<Self> {
        let mut buf = Vec::with_capacity(FLUSH_THRESHOLD + 4096);
        write_sheet_header(&mut buf, opts, None);

        let mut state = Self {
            compressor: StreamingCompressor::new(level),
            buf,
            next_row: 1,
            max_cols_written: headers.len(),
            col_letters: precompute_col_letters(headers.len().max(32)),
            nan_policy,
            auto_filter: opts.auto_filter,
        };

        if !headers.is_empty() {
            state.write_header_row(headers, sst)?;
        }
        Ok(state)
    }

    pub fn ensure_cols(&mut self, ncols: usize) -> Result<()> {
        if ncols > MAX_COLS {
            return Err(TurboError::value(format!(
                "Column count {ncols} exceeds Excel limit ({MAX_COLS})"
            )));
        }
        if ncols > self.max_cols_written {
            self.max_cols_written = ncols;
        }
        while self.col_letters.len() < ncols {
            let (b, start) = col_to_letters_buf(self.col_letters.len());
            self.col_letters.push(b[start..].into());
        }
        Ok(())
    }

    fn write_header_row(&mut self, headers: &[String], mut sst: Option<&mut SstBuilder>) -> Result<()> {
        self.ensure_cols(headers.len())?;
        let mut int_buf = itoa::Buffer::new();
        self.buf.extend_from_slice(b"<row r=\"1\">");
        for (col_idx, h) in headers.iter().enumerate() {
            write_cell_str(
                &mut self.buf,
                &self.col_letters[col_idx],
                b"1",
                h,
                sst.as_deref_mut(),
                &mut int_buf,
            );
        }
        self.buf.extend_from_slice(b"</row>");
        self.next_row = 2;
        self.maybe_flush()
    }

    /// Begin a new row and return its 1-based Excel row number.
    #[inline]
    pub fn begin_row(&mut self) -> Result<usize> {
        if self.next_row > MAX_ROWS {
            return Err(TurboError::value(format!(
                "Row count exceeds Excel limit ({MAX_ROWS})"
            )));
        }
        let r = self.next_row;
        self.next_row += 1;
        let mut int_buf = itoa::Buffer::new();
        self.buf.extend_from_slice(b"<row r=\"");
        self.buf.extend_from_slice(int_buf.format(r).as_bytes());
        self.buf.extend_from_slice(b"\">");
        Ok(r)
    }

    #[inline]
    pub fn end_row(&mut self) -> Result<()> {
        self.buf.extend_from_slice(b"</row>");
        self.maybe_flush()
    }

    #[inline]
    pub fn col_letter(&self, col_idx: usize) -> &[u8] {
        &self.col_letters[col_idx]
    }

    #[inline]
    pub fn buf_mut(&mut self) -> &mut Vec<u8> {
        &mut self.buf
    }

    #[inline]
    pub fn nan_policy(&self) -> NanPolicy {
        self.nan_policy
    }

    #[inline]
    pub fn maybe_flush(&mut self) -> Result<()> {
        if self.buf.len() >= FLUSH_THRESHOLD {
            self.compressor.write_chunk(&self.buf)?;
            self.buf.clear();
        }
        Ok(())
    }

    #[cfg(test)]
    pub fn write_row_values(&mut self, cells: &[CellValue], mut sst: Option<&mut SstBuilder>) -> Result<()> {
        self.ensure_cols(cells.len())?;
        let r = self.begin_row()?;
        let mut row_int_buf = itoa::Buffer::new();
        let row_str = row_int_buf.format(r).as_bytes();
        let mut cell_int_buf = itoa::Buffer::new();
        let mut flt_buf = zmij::Buffer::new();

        for (col_idx, cell) in cells.iter().enumerate() {
            let col_ref = &self.col_letters[col_idx];
            match cell {
                CellValue::Empty => {}
                CellValue::Int(v) => write_cell_int(&mut self.buf, col_ref, row_str, *v, &mut cell_int_buf),
                CellValue::Float(v) => {
                    write_cell_float(&mut self.buf, col_ref, row_str, *v, &mut flt_buf, self.nan_policy)?;
                }
                CellValue::Bool(v) => write_cell_bool(&mut self.buf, col_ref, row_str, *v),
                CellValue::Str(s) => write_cell_str(&mut self.buf, col_ref, row_str, s, sst.as_deref_mut(), &mut cell_int_buf),
                CellValue::Date(ser) => write_cell_date_serial(&mut self.buf, col_ref, row_str, *ser, &mut cell_int_buf),
                CellValue::DateTime(ser) => write_cell_datetime_serial(&mut self.buf, col_ref, row_str, *ser, &mut flt_buf),
            }
        }
        self.end_row()
    }

    pub fn finish(mut self, path: String) -> Result<CompressedEntry> {
        let total_rows = self.next_row.saturating_sub(1);
        write_sheet_footer(&mut self.buf, self.auto_filter, total_rows, self.max_cols_written);
        self.compressor.write_chunk(&self.buf)?;
        self.compressor.finish(path)
    }
}

/// Serialize a columnar sheet directly through a 128KB rolling buffer into a `CompressedEntry`.
pub fn serialize_columnar_sheet(
    path: String,
    headers: &[String],
    columns: &[ColumnData],
    opts: &SheetOptions,
    level: u32,
    nan_policy: NanPolicy,
    mut sst: Option<&mut SstBuilder>,
) -> Result<CompressedEntry> {
    let total_cols = headers.len().max(columns.len());
    if total_cols > MAX_COLS {
        return Err(TurboError::value(format!(
            "Column count {total_cols} exceeds Excel limit ({MAX_COLS})"
        )));
    }
    let data_rows = columns.iter().map(ColumnData::len).max().unwrap_or(0);
    let header_rows = usize::from(!headers.is_empty());
    let total_rows = data_rows + header_rows;
    if total_rows > MAX_ROWS {
        return Err(TurboError::value(format!(
            "Row count {total_rows} exceeds Excel limit ({MAX_ROWS})"
        )));
    }

    let col_letters = precompute_col_letters(total_cols);
    let mut compressor = StreamingCompressor::new(level);
    let mut buf = Vec::with_capacity(FLUSH_THRESHOLD + 4096);
    let mut row_int_buf = itoa::Buffer::new();
    let mut cell_int_buf = itoa::Buffer::new();
    let mut flt_buf = zmij::Buffer::new();

    write_sheet_header(&mut buf, opts, Some((total_rows, total_cols)));

    if !headers.is_empty() {
        buf.extend_from_slice(b"<row r=\"1\">");
        for (col_idx, h) in headers.iter().enumerate() {
            write_cell_str(
                &mut buf,
                &col_letters[col_idx],
                b"1",
                h,
                sst.as_deref_mut(),
                &mut cell_int_buf,
            );
        }
        buf.extend_from_slice(b"</row>");
    }

    let row_offset = 1 + header_rows;
    for row_idx in 0..data_rows {
        let excel_row = row_idx + row_offset;
        let row_str = row_int_buf.format(excel_row).as_bytes();
        buf.extend_from_slice(b"<row r=\"");
        buf.extend_from_slice(row_str);
        buf.extend_from_slice(b"\">");

        for (col_idx, col) in columns.iter().enumerate() {
            let col_ref = &col_letters[col_idx];
            match col {
                ColumnData::Ints(v) => {
                    if let Some(&val) = v.get(row_idx) {
                        write_cell_int(&mut buf, col_ref, row_str, val, &mut cell_int_buf);
                    }
                }
                ColumnData::Floats(v) => {
                    if let Some(&val) = v.get(row_idx) {
                        write_cell_float(&mut buf, col_ref, row_str, val, &mut flt_buf, nan_policy)?;
                    }
                }
                ColumnData::Bools(v) => {
                    if let Some(&val) = v.get(row_idx) {
                        write_cell_bool(&mut buf, col_ref, row_str, val);
                    }
                }
                ColumnData::Strings(arena) => {
                    if let Some(s) = arena.get(row_idx) {
                        write_cell_str(&mut buf, col_ref, row_str, s, sst.as_deref_mut(), &mut cell_int_buf);
                    }
                }
                ColumnData::OptInts(v) => {
                    if let Some(Some(val)) = v.get(row_idx) {
                        write_cell_int(&mut buf, col_ref, row_str, *val, &mut cell_int_buf);
                    }
                }
                ColumnData::OptFloats(v) => {
                    if let Some(Some(val)) = v.get(row_idx) {
                        write_cell_float(&mut buf, col_ref, row_str, *val, &mut flt_buf, nan_policy)?;
                    }
                }
                ColumnData::OptBools(v) => {
                    if let Some(Some(val)) = v.get(row_idx) {
                        write_cell_bool(&mut buf, col_ref, row_str, *val);
                    }
                }
                ColumnData::Dates(v) => {
                    if let Some(Some(ser)) = v.get(row_idx) {
                        write_cell_date_serial(&mut buf, col_ref, row_str, *ser, &mut cell_int_buf);
                    }
                }
                ColumnData::DateTimes(v) => {
                    if let Some(Some(ser)) = v.get(row_idx) {
                        write_cell_datetime_serial(&mut buf, col_ref, row_str, *ser, &mut flt_buf);
                    }
                }
                ColumnData::Mixed(v) => {
                    if let Some(cell) = v.get(row_idx) {
                        match cell {
                            CellValue::Empty => {}
                            CellValue::Int(val) => {
                                write_cell_int(&mut buf, col_ref, row_str, *val, &mut cell_int_buf);
                            }
                            CellValue::Float(val) => {
                                write_cell_float(&mut buf, col_ref, row_str, *val, &mut flt_buf, nan_policy)?;
                            }
                            CellValue::Bool(val) => write_cell_bool(&mut buf, col_ref, row_str, *val),
                            CellValue::Str(s) => {
                                write_cell_str(&mut buf, col_ref, row_str, s, sst.as_deref_mut(), &mut cell_int_buf);
                            }
                            CellValue::Date(ser) => {
                                write_cell_date_serial(&mut buf, col_ref, row_str, *ser, &mut cell_int_buf);
                            }
                            CellValue::DateTime(ser) => {
                                write_cell_datetime_serial(&mut buf, col_ref, row_str, *ser, &mut flt_buf);
                            }
                        }
                    }
                }
            }
        }

        buf.extend_from_slice(b"</row>");
        if buf.len() >= FLUSH_THRESHOLD {
            compressor.write_chunk(&buf)?;
            buf.clear();
        }
    }

    write_sheet_footer(&mut buf, opts.auto_filter, total_rows, total_cols);
    compressor.write_chunk(&buf)?;
    compressor.finish(path)
}
