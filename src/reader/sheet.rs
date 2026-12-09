//! Streaming byte-level worksheet XML scanner with early exit and column projection.

use crate::error::Result;
use crate::reader::metadata::{find_attr, parse_dimension_hint, parse_u32, tag_local_name, trim_ascii, try_parse_i64};
use crate::util::cell_ref::parse_cell_ref;
use crate::util::date::{serial_to_datetime, ExcelDateTime};
use crate::util::xml_escape::unescape_xml;
use crate::zip_io::EntryStream;
use memchr::memchr;
use std::io::Read;
use std::sync::Arc;

const BUF_CHUNK: usize = 64 * 1024;

#[derive(Debug, Clone)]
pub enum ParsedCell {
    Empty,
    Int(i64),
    Float(f64),
    Bool(bool),
    Sst(u32),
    Str(String),
    Date(ExcelDateTime),
}

impl ParsedCell {
    #[inline]
    pub fn is_empty(&self) -> bool {
        matches!(self, Self::Empty)
    }
}

#[derive(Debug, Clone)]
pub struct ReadOptions {
    pub start_row: usize,
    pub end_row: Option<usize>,
    pub columns: Option<Vec<usize>>,
    pub skip_empty: bool,
    pub dates: bool,
    pub fill_merged: bool,
}

impl Default for ReadOptions {
    fn default() -> Self {
        Self {
            start_row: 0,
            end_row: None,
            columns: None,
            skip_empty: false,
            dates: true,
            fill_merged: false,
        }
    }
}

pub struct ParsedRow {
    pub row_idx: usize,
    pub cells: Vec<ParsedCell>,
}

/// Column projection lookup table: maps raw 0-based Excel col -> output index.
struct ColProjection {
    map: Vec<Option<usize>>,
    out_width: usize,
}

impl ColProjection {
    fn from_cols(cols: &[usize]) -> Self {
        let max_c = cols.iter().copied().max().unwrap_or(0);
        let mut map = vec![None; max_c + 1];
        for (out_idx, &raw_col) in cols.iter().enumerate() {
            map[raw_col] = Some(out_idx);
        }
        Self {
            map,
            out_width: cols.len(),
        }
    }

    #[inline]
    fn map_col(&self, raw_col: usize) -> Option<usize> {
        self.map.get(raw_col).copied().flatten()
    }
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum CellKind {
    Number,
    SharedString,
    Bool,
    InlineStr,
    FormulaStr,
    Error,
}

/// Streaming worksheet XML parser over `EntryStream`.
/// Decompresses on demand and stops immediately once `row_idx >= end_row` or `</sheetData>`.
pub struct SheetScanner {
    stream: EntryStream,
    buf: Vec<u8>,
    pos: usize,
    eof: bool,
    done: bool,
    in_sheet_data: bool,
    next_row_idx: usize,
    dim_hint: Option<(usize, usize)>,
    date_xfs: Arc<[bool]>,
    is_1904: bool,
    opts: ReadOptions,
    projection: Option<ColProjection>,
}

impl SheetScanner {
    pub fn new(
        stream: EntryStream,
        date_xfs: Arc<[bool]>,
        is_1904: bool,
        opts: ReadOptions,
    ) -> Self {
        let projection = opts.columns.as_deref().map(ColProjection::from_cols);
        Self {
            stream,
            buf: Vec::with_capacity(BUF_CHUNK * 2),
            pos: 0,
            eof: false,
            done: false,
            in_sheet_data: false,
            next_row_idx: 0,
            dim_hint: None,
            date_xfs,
            is_1904,
            opts,
            projection,
        }
    }

    pub fn dimension_hint(&self) -> Option<(usize, usize)> {
        self.dim_hint
    }

    /// Ensure at least one complete byte chunk is available or EOF reached.
    fn fill_more(&mut self) -> Result<bool> {
        if self.eof {
            return Ok(false);
        }
        // Compact consumed bytes when pos has advanced significantly
        if self.pos > 0 && self.pos >= self.buf.len() / 2 {
            let remaining = self.buf.len() - self.pos;
            self.buf.copy_within(self.pos.., 0);
            self.buf.truncate(remaining);
            self.pos = 0;
        }
        let old_len = self.buf.len();
        self.buf.resize(old_len + BUF_CHUNK, 0);
        let n = self.stream.read(&mut self.buf[old_len..])?;
        self.buf.truncate(old_len + n);
        if n == 0 {
            self.eof = true;
            return Ok(false);
        }
        Ok(true)
    }

    /// Find the next `<tag...>` slice, refilling from the stream if a tag crosses a chunk boundary.
    /// Returns `(tag_start_offset_in_buf, tag_end_offset_in_buf)` excluding `<` and `>`.
    fn next_tag_range(&mut self) -> Result<Option<(usize, usize)>> {
        loop {
            if let Some(lt_rel) = memchr(b'<', &self.buf[self.pos..]) {
                let lt = self.pos + lt_rel;
                if let Some(gt_rel) = memchr(b'>', &self.buf[lt + 1..]) {
                    let start = lt + 1;
                    let end = start + gt_rel;
                    self.pos = end + 1;
                    return Ok(Some((start, end)));
                }
                // Tag spans buffer boundary: keep from `<` and read more
                self.pos = lt;
                if !self.fill_more()? {
                    return Ok(None);
                }
            } else {
                // Discard scanned non-tag bytes and refill
                self.pos = self.buf.len();
                if !self.fill_more()? {
                    return Ok(None);
                }
            }
        }
    }

    /// Read text bytes from current `self.pos` up to the next `<` (without consuming `<`).
    fn read_text_until_lt(&mut self) -> Result<Option<(usize, usize)>> {
        loop {
            if let Some(lt_rel) = memchr(b'<', &self.buf[self.pos..]) {
                let start = self.pos;
                let end = start + lt_rel;
                self.pos = end;
                return Ok(Some((start, end)));
            }
            if !self.fill_more()? {
                return Ok(None);
            }
        }
    }

    /// Scan the remaining stream (after `</sheetData>` or early stop) for `<mergeCells>`.
    /// Returns 0-based inclusive `(start_row, start_col, end_row, end_col)` ranges.
    pub fn scan_merged_cells(&mut self) -> Result<Vec<(usize, usize, usize, usize)>> {
        let mut merges = Vec::new();
        let mut in_merge_cells = false;

        while let Some((t_start, t_end)) = self.next_tag_range()? {
            let tag = &self.buf[t_start..t_end];
            if tag.starts_with(b"/") {
                if in_merge_cells && tag_local_name(&tag[1..]) == b"mergeCells" {
                    break;
                }
                continue;
            }
            let name = tag_local_name(tag);
            if name == b"mergeCells" {
                if tag.ends_with(b"/") {
                    break;
                }
                in_merge_cells = true;
            } else if in_merge_cells && name == b"mergeCell" {
                if let Some(r_val) = find_attr(tag, b"ref") {
                    if let Some(range) = parse_merge_ref(r_val) {
                        merges.push(range);
                    }
                }
            }
        }
        Ok(merges)
    }

    /// Read the next matching row within `[start_row, end_row)`. Returns `Ok(None)` at EOF / early stop.
    pub fn next_row(&mut self) -> Result<Option<ParsedRow>> {
        if self.done {
            return Ok(None);
        }

        while let Some((t_start, t_end)) = self.next_tag_range()? {
            let tag = &self.buf[t_start..t_end];

            if !self.in_sheet_data {
                if tag.starts_with(b"/") {
                    continue;
                }
                match tag_local_name(tag) {
                    b"dimension" => {
                        self.dim_hint = parse_dimension_hint(tag);
                    }
                    b"sheetData" => {
                        if tag.ends_with(b"/") {
                            self.done = true;
                            return Ok(None);
                        }
                        self.in_sheet_data = true;
                    }
                    _ => {}
                }
                continue;
            }

            if tag.starts_with(b"/") {
                if tag_local_name(&tag[1..]) == b"sheetData" {
                    self.done = true;
                    return Ok(None);
                }
                continue;
            }

            if tag_local_name(tag) != b"row" {
                continue;
            }

            let row_idx = find_attr(tag, b"r")
                .and_then(parse_u32)
                .filter(|&r| r > 0)
                .map_or(self.next_row_idx, |r| (r - 1) as usize);
            self.next_row_idx = row_idx + 1;

            if let Some(end_r) = self.opts.end_row {
                if row_idx >= end_r {
                    self.done = true;
                    return Ok(None);
                }
            }

            let is_self_closing = tag.ends_with(b"/");
            if row_idx < self.opts.start_row {
                if !is_self_closing {
                    self.skip_until_end_row()?;
                }
                continue;
            }

            if is_self_closing {
                if !self.opts.skip_empty {
                    let cells = match &self.projection {
                        Some(p) => vec![ParsedCell::Empty; p.out_width],
                        None => Vec::new(),
                    };
                    return Ok(Some(ParsedRow { row_idx, cells }));
                }
                continue;
            }

            let row = self.parse_row_cells(row_idx)?;
            if self.opts.skip_empty && row.cells.iter().all(ParsedCell::is_empty) {
                continue;
            }
            return Ok(Some(row));
        }

        self.done = true;
        Ok(None)
    }

    fn skip_until_end_row(&mut self) -> Result<()> {
        while let Some((t_start, t_end)) = self.next_tag_range()? {
            let tag = &self.buf[t_start..t_end];
            if tag.starts_with(b"/") && tag_local_name(&tag[1..]) == b"row" {
                return Ok(());
            }
        }
        Ok(())
    }

    fn parse_row_cells(&mut self, row_idx: usize) -> Result<ParsedRow> {
        let mut cells: Vec<ParsedCell> = match &self.projection {
            Some(p) => vec![ParsedCell::Empty; p.out_width],
            None => Vec::with_capacity(self.dim_hint.map_or(16, |(_, c)| c.min(256))),
        };
        let mut next_col = 0usize;

        while let Some((t_start, t_end)) = self.next_tag_range()? {
            let tag = &self.buf[t_start..t_end];
            if tag.starts_with(b"/") {
                if tag_local_name(&tag[1..]) == b"row" {
                    break;
                }
                continue;
            }

            if tag_local_name(tag) != b"c" {
                continue;
            }

            let is_self_closing = tag.ends_with(b"/");
            let attrs = parse_cell_attrs(tag);
            let col_idx = attrs
                .r
                .and_then(|r| parse_cell_ref(r).map(|(_, c)| c))
                .unwrap_or(next_col);
            next_col = col_idx + 1;

            if is_self_closing {
                continue;
            }

            let out_col = match &self.projection {
                Some(p) => match p.map_col(col_idx) {
                    Some(mapped) => mapped,
                    None => {
                        self.skip_until_end_cell()?;
                        continue;
                    }
                },
                None => col_idx,
            };

            let kind = match attrs.t {
                Some(b"s") => CellKind::SharedString,
                Some(b"b") => CellKind::Bool,
                Some(b"inlineStr") => CellKind::InlineStr,
                Some(b"str") => CellKind::FormulaStr,
                Some(b"e") => CellKind::Error,
                _ => CellKind::Number,
            };
            let is_date_style = self.opts.dates
                && kind == CellKind::Number
                && attrs
                    .s
                    .and_then(parse_u32)
                    .and_then(|idx| self.date_xfs.get(idx as usize).copied())
                    .unwrap_or(false);

            let val = self.parse_cell_body(kind, is_date_style)?;
            if !val.is_empty() {
                if out_col >= cells.len() {
                    cells.resize(out_col + 1, ParsedCell::Empty);
                }
                cells[out_col] = val;
            }
        }

        Ok(ParsedRow { row_idx, cells })
    }

    fn skip_until_end_cell(&mut self) -> Result<()> {
        while let Some((t_start, t_end)) = self.next_tag_range()? {
            let tag = &self.buf[t_start..t_end];
            if tag.starts_with(b"/") && tag_local_name(&tag[1..]) == b"c" {
                return Ok(());
            }
        }
        Ok(())
    }

    fn parse_cell_body(&mut self, kind: CellKind, is_date_style: bool) -> Result<ParsedCell> {
        let mut value = ParsedCell::Empty;
        let mut inline_acc: Option<String> = None;
        let mut in_rph = false;

        while let Some((t_start, t_end)) = self.next_tag_range()? {
            let tag = &self.buf[t_start..t_end];
            if tag.starts_with(b"/") {
                let name = tag_local_name(&tag[1..]);
                if name == b"c" {
                    break;
                }
                if name == b"rPh" {
                    in_rph = false;
                }
                continue;
            }

            if tag.ends_with(b"/") {
                continue;
            }

            let name = tag_local_name(tag);
            match name {
                b"v" => {
                    if let Some((v_start, v_end)) = self.read_text_until_lt()? {
                        let raw = &self.buf[v_start..v_end];
                        value = decode_v_value(raw, kind, is_date_style, self.is_1904);
                    }
                }
                b"rPh" => {
                    in_rph = true;
                }
                b"t" if kind == CellKind::InlineStr && !in_rph => {
                    if let Some((v_start, v_end)) = self.read_text_until_lt()? {
                        let raw = &self.buf[v_start..v_end];
                        let s = unescape_xml(raw);
                        match &mut inline_acc {
                            Some(acc) => acc.push_str(&s),
                            None => inline_acc = Some(s.into_owned()),
                        }
                    }
                }
                b"f" => {
                    // Formula expression: skip text up to `</f>` so it never interferes with `<v>`.
                    let _ = self.read_text_until_lt()?;
                }
                _ => {}
            }
        }

        if let Some(s) = inline_acc {
            return Ok(ParsedCell::Str(s));
        }
        Ok(value)
    }
}

#[inline]
fn parse_merge_ref(s: &[u8]) -> Option<(usize, usize, usize, usize)> {
    let colon = memchr(b':', s)?;
    let (r1, c1) = parse_cell_ref(&s[..colon])?;
    let (r2, c2) = parse_cell_ref(&s[colon + 1..])?;
    Some((r1.min(r2), c1.min(c2), r1.max(r2), c1.max(c2)))
}

struct CellAttrs<'a> {
    r: Option<&'a [u8]>,
    t: Option<&'a [u8]>,
    s: Option<&'a [u8]>,
}

/// Single-pass extraction of `r`, `t`, `s` attributes from a `<c ...>` tag.
#[inline]
fn parse_cell_attrs(tag: &[u8]) -> CellAttrs<'_> {
    let mut attrs = CellAttrs {
        r: None,
        t: None,
        s: None,
    };
    let mut i = 1; // skip 'c' (or prefix)
    while i < tag.len() && !tag[i].is_ascii_whitespace() {
        i += 1;
    }
    while i < tag.len() {
        while i < tag.len() && tag[i].is_ascii_whitespace() {
            i += 1;
        }
        if i >= tag.len() || tag[i] == b'/' {
            break;
        }
        let name_start = i;
        while i < tag.len() && tag[i] != b'=' && !tag[i].is_ascii_whitespace() {
            i += 1;
        }
        let name = &tag[name_start..i];
        while i < tag.len() && tag[i].is_ascii_whitespace() {
            i += 1;
        }
        if i >= tag.len() || tag[i] != b'=' {
            continue;
        }
        i += 1;
        while i < tag.len() && tag[i].is_ascii_whitespace() {
            i += 1;
        }
        if i >= tag.len() {
            break;
        }
        let quote = tag[i];
        if quote != b'"' && quote != b'\'' {
            continue;
        }
        i += 1;
        let val_start = i;
        let Some(end_rel) = memchr(quote, &tag[val_start..]) else {
            break;
        };
        let val = &tag[val_start..val_start + end_rel];
        i = val_start + end_rel + 1;
        match name {
            b"r" => attrs.r = Some(val),
            b"t" => attrs.t = Some(val),
            b"s" => attrs.s = Some(val),
            _ => {}
        }
    }
    attrs
}

#[inline]
fn decode_v_value(raw: &[u8], kind: CellKind, is_date_style: bool, is_1904: bool) -> ParsedCell {
    match kind {
        CellKind::SharedString => match parse_u32(trim_ascii(raw)) {
            Some(idx) => ParsedCell::Sst(idx),
            None => ParsedCell::Empty,
        },
        CellKind::Bool => {
            let t = trim_ascii(raw);
            ParsedCell::Bool(t == b"1" || t.eq_ignore_ascii_case(b"true"))
        }
        CellKind::FormulaStr | CellKind::Error => ParsedCell::Str(unescape_xml(raw).into_owned()),
        CellKind::InlineStr => ParsedCell::Empty,
        CellKind::Number => {
            let trimmed = trim_ascii(raw);
            if trimmed.is_empty() {
                return ParsedCell::Empty;
            }
            if is_date_style {
                if let Ok(serial) = fast_float2::parse::<f64, _>(trimmed) {
                    if let Some(dt) = serial_to_datetime(serial, is_1904) {
                        return ParsedCell::Date(dt);
                    }
                    return ParsedCell::Float(serial);
                }
                return ParsedCell::Empty;
            }
            if let Some(i) = try_parse_i64(trimmed) {
                ParsedCell::Int(i)
            } else if let Ok(f) = fast_float2::parse::<f64, _>(trimmed) {
                ParsedCell::Float(f)
            } else {
                ParsedCell::Empty
            }
        }
    }
}
