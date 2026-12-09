//! Zero-dependency Arrow C Data Interface & C Stream Interface (PyCapsule protocol).
//!
//! Enables zero-copy handoff between `turboxlsx` and PyArrow / Polars / DuckDB / Pandas
//! without adding any Rust or Python Arrow crate dependencies.

use crate::error::{Result, TurboError};
use crate::reader::cell_to_header_string;
use crate::reader::sheet::{ParsedCell, ParsedRow};
use crate::reader::sst::SharedStrings;
use crate::util::date::{civil_from_days, date_to_excel_serial, days_from_civil, ExcelDateTime};
use crate::writer::column::{ColumnData, StringArena};
use pyo3::exceptions::PyValueError;
use pyo3::prelude::*;
use pyo3::types::PyCapsule;
use rayon::prelude::*;
use std::ffi::{c_char, c_int, c_void, CStr, CString};
use std::ptr;
use std::sync::Mutex;

const ARROW_FLAG_NULLABLE: i64 = 2;
const EINVAL: c_int = 22;

// ---------------------------------------------------------------------------
// Arrow C Data / Stream Interface ABI structs
// ---------------------------------------------------------------------------

#[repr(C)]
pub struct ArrowSchema {
    pub format: *const c_char,
    pub name: *const c_char,
    pub metadata: *const c_char,
    pub flags: i64,
    pub n_children: i64,
    pub children: *mut *mut ArrowSchema,
    pub dictionary: *mut ArrowSchema,
    pub release: Option<unsafe extern "C" fn(*mut ArrowSchema)>,
    pub private_data: *mut c_void,
}

unsafe impl Send for ArrowSchema {}

#[repr(C)]
pub struct ArrowArray {
    pub length: i64,
    pub null_count: i64,
    pub offset: i64,
    pub n_buffers: i64,
    pub n_children: i64,
    pub buffers: *mut *const c_void,
    pub children: *mut *mut ArrowArray,
    pub dictionary: *mut ArrowArray,
    pub release: Option<unsafe extern "C" fn(*mut ArrowArray)>,
    pub private_data: *mut c_void,
}

unsafe impl Send for ArrowArray {}

#[repr(C)]
pub struct ArrowArrayStream {
    pub get_schema: Option<unsafe extern "C" fn(*mut ArrowArrayStream, *mut ArrowSchema) -> c_int>,
    pub get_next: Option<unsafe extern "C" fn(*mut ArrowArrayStream, *mut ArrowArray) -> c_int>,
    pub get_last_error: Option<unsafe extern "C" fn(*mut ArrowArrayStream) -> *const c_char>,
    pub release: Option<unsafe extern "C" fn(*mut ArrowArrayStream)>,
    pub private_data: *mut c_void,
}

unsafe impl Send for ArrowArrayStream {}

// ---------------------------------------------------------------------------
// Exporter: Rust columnar buffers -> ArrowSchema / ArrowArray / ArrowArrayStream
// ---------------------------------------------------------------------------

pub enum ArrowColBuffer {
    Null(usize),
    Int64 {
        values: Vec<i64>,
        validity: Option<Vec<u8>>,
        null_count: usize,
    },
    Float64 {
        values: Vec<f64>,
        validity: Option<Vec<u8>>,
        null_count: usize,
    },
    Bool {
        values: Vec<u8>, // LSB bit-packed
        validity: Option<Vec<u8>>,
        len: usize,
        null_count: usize,
    },
    Utf8 {
        offsets: Vec<i32>,
        data: Vec<u8>,
        validity: Option<Vec<u8>>,
        null_count: usize,
    },
    LargeUtf8 {
        offsets: Vec<i64>,
        data: Vec<u8>,
        validity: Option<Vec<u8>>,
        null_count: usize,
    },
    Date32 {
        values: Vec<i32>,
        validity: Option<Vec<u8>>,
        null_count: usize,
    },
    TimestampUs {
        values: Vec<i64>,
        validity: Option<Vec<u8>>,
        null_count: usize,
    },
}

impl ArrowColBuffer {
    fn format_str(&self) -> &'static CStr {
        match self {
            Self::Null(_) => c"n",
            Self::Int64 { .. } => c"l",
            Self::Float64 { .. } => c"g",
            Self::Bool { .. } => c"b",
            Self::Utf8 { .. } => c"u",
            Self::LargeUtf8 { .. } => c"U",
            Self::Date32 { .. } => c"tdD",
            Self::TimestampUs { .. } => c"tsu:",
        }
    }

    fn len(&self) -> usize {
        match self {
            Self::Null(n) => *n,
            Self::Int64 { values, .. } => values.len(),
            Self::Float64 { values, .. } => values.len(),
            Self::Bool { len, .. } => *len,
            Self::Utf8 { offsets, .. } => offsets.len().saturating_sub(1),
            Self::LargeUtf8 { offsets, .. } => offsets.len().saturating_sub(1),
            Self::Date32 { values, .. } => values.len(),
            Self::TimestampUs { values, .. } => values.len(),
        }
    }
}

pub struct ArrowTableData {
    pub names: Vec<String>,
    pub columns: Vec<ArrowColBuffer>,
    pub num_rows: usize,
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum InferredType {
    Null,
    Int64,
    Float64,
    Bool,
    Date32,
    TimestampUs,
    Utf8,
}

#[inline]
fn set_bit(bitmap: &mut [u8], idx: usize) {
    bitmap[idx >> 3] |= 1 << (idx & 7);
}

#[inline]
fn get_bit(bitmap: &[u8], idx: usize) -> bool {
    (bitmap[idx >> 3] & (1 << (idx & 7))) != 0
}

#[inline]
fn datetime_to_unix_us(dt: ExcelDateTime) -> i64 {
    match dt {
        ExcelDateTime::Date { year, month, day } => {
            days_from_civil(year, month, day) * 86_400_000_000
        }
        ExcelDateTime::DateTime {
            year,
            month,
            day,
            hour,
            minute,
            second,
            microsecond,
        } => {
            let days = days_from_civil(year, month, day);
            let secs = hour as i64 * 3600 + minute as i64 * 60 + second as i64;
            days * 86_400_000_000 + secs * 1_000_000 + microsecond as i64
        }
    }
}

fn build_arrow_column(rows: &[ParsedRow], col_idx: usize, sst: &SharedStrings) -> ArrowColBuffer {
    let n = rows.len();
    if n == 0 {
        return ArrowColBuffer::Null(0);
    }

    // Pass 1: infer tightest Arrow column type
    let mut ty = InferredType::Null;
    let mut has_null = false;
    for row in rows {
        let cell = row.cells.get(col_idx).unwrap_or(&ParsedCell::Empty);
        match cell {
            ParsedCell::Empty => {
                has_null = true;
            }
            ParsedCell::Int(_) => {
                ty = match ty {
                    InferredType::Null | InferredType::Int64 => InferredType::Int64,
                    InferredType::Float64 => InferredType::Float64,
                    _ => InferredType::Utf8,
                };
            }
            ParsedCell::Float(_) => {
                ty = match ty {
                    InferredType::Null | InferredType::Int64 | InferredType::Float64 => {
                        InferredType::Float64
                    }
                    _ => InferredType::Utf8,
                };
            }
            ParsedCell::Bool(_) => {
                ty = match ty {
                    InferredType::Null | InferredType::Bool => InferredType::Bool,
                    _ => InferredType::Utf8,
                };
            }
            ParsedCell::Date(ExcelDateTime::Date { .. }) => {
                ty = match ty {
                    InferredType::Null | InferredType::Date32 => InferredType::Date32,
                    InferredType::TimestampUs => InferredType::TimestampUs,
                    _ => InferredType::Utf8,
                };
            }
            ParsedCell::Date(ExcelDateTime::DateTime { .. }) => {
                ty = match ty {
                    InferredType::Null | InferredType::Date32 | InferredType::TimestampUs => {
                        InferredType::TimestampUs
                    }
                    _ => InferredType::Utf8,
                };
            }
            ParsedCell::Sst(_) | ParsedCell::Str(_) => {
                ty = InferredType::Utf8;
            }
        }
        if ty == InferredType::Utf8 && has_null {
            break;
        }
    }

    let bitmap_len = n.div_ceil(8);
    match ty {
        InferredType::Null => ArrowColBuffer::Null(n),
        InferredType::Int64 => {
            let mut values = vec![0i64; n];
            let mut validity = has_null.then(|| vec![0u8; bitmap_len]);
            let mut null_count = 0usize;
            for (i, row) in rows.iter().enumerate() {
                match row.cells.get(col_idx) {
                    Some(ParsedCell::Int(v)) => {
                        values[i] = *v;
                        if let Some(ref mut bm) = validity {
                            set_bit(bm, i);
                        }
                    }
                    _ => null_count += 1,
                }
            }
            ArrowColBuffer::Int64 {
                values,
                validity,
                null_count,
            }
        }
        InferredType::Float64 => {
            let mut values = vec![0.0f64; n];
            let mut validity = has_null.then(|| vec![0u8; bitmap_len]);
            let mut null_count = 0usize;
            for (i, row) in rows.iter().enumerate() {
                match row.cells.get(col_idx) {
                    Some(ParsedCell::Float(v)) => {
                        values[i] = *v;
                        if let Some(ref mut bm) = validity {
                            set_bit(bm, i);
                        }
                    }
                    Some(ParsedCell::Int(v)) => {
                        values[i] = *v as f64;
                        if let Some(ref mut bm) = validity {
                            set_bit(bm, i);
                        }
                    }
                    _ => null_count += 1,
                }
            }
            ArrowColBuffer::Float64 {
                values,
                validity,
                null_count,
            }
        }
        InferredType::Bool => {
            let mut values = vec![0u8; bitmap_len];
            let mut validity = has_null.then(|| vec![0u8; bitmap_len]);
            let mut null_count = 0usize;
            for (i, row) in rows.iter().enumerate() {
                match row.cells.get(col_idx) {
                    Some(ParsedCell::Bool(b)) => {
                        if *b {
                            set_bit(&mut values, i);
                        }
                        if let Some(ref mut bm) = validity {
                            set_bit(bm, i);
                        }
                    }
                    _ => null_count += 1,
                }
            }
            ArrowColBuffer::Bool {
                values,
                validity,
                len: n,
                null_count,
            }
        }
        InferredType::Date32 => {
            let mut values = vec![0i32; n];
            let mut validity = has_null.then(|| vec![0u8; bitmap_len]);
            let mut null_count = 0usize;
            for (i, row) in rows.iter().enumerate() {
                match row.cells.get(col_idx) {
                    Some(ParsedCell::Date(ExcelDateTime::Date { year, month, day })) => {
                        values[i] = days_from_civil(*year, *month, *day) as i32;
                        if let Some(ref mut bm) = validity {
                            set_bit(bm, i);
                        }
                    }
                    _ => null_count += 1,
                }
            }
            ArrowColBuffer::Date32 {
                values,
                validity,
                null_count,
            }
        }
        InferredType::TimestampUs => {
            let mut values = vec![0i64; n];
            let mut validity = has_null.then(|| vec![0u8; bitmap_len]);
            let mut null_count = 0usize;
            for (i, row) in rows.iter().enumerate() {
                match row.cells.get(col_idx) {
                    Some(ParsedCell::Date(dt)) => {
                        values[i] = datetime_to_unix_us(*dt);
                        if let Some(ref mut bm) = validity {
                            set_bit(bm, i);
                        }
                    }
                    _ => null_count += 1,
                }
            }
            ArrowColBuffer::TimestampUs {
                values,
                validity,
                null_count,
            }
        }
        InferredType::Utf8 => {
            let mut data = Vec::with_capacity(n.saturating_mul(12));
            let mut offsets_u64 = Vec::with_capacity(n + 1);
            offsets_u64.push(0usize);
            let mut validity = has_null.then(|| vec![0u8; bitmap_len]);
            let mut null_count = 0usize;
            let mut int_buf = itoa::Buffer::new();
            let mut flt_buf = zmij::Buffer::new();
            let mut iso_buf = String::with_capacity(26);

            for (i, row) in rows.iter().enumerate() {
                match row.cells.get(col_idx).unwrap_or(&ParsedCell::Empty) {
                    ParsedCell::Empty => {
                        null_count += 1;
                    }
                    ParsedCell::Sst(si) => {
                        if let Some(s) = sst.get(*si as usize) {
                            data.extend_from_slice(s.as_bytes());
                            if let Some(ref mut bm) = validity {
                                set_bit(bm, i);
                            }
                        } else {
                            null_count += 1;
                        }
                    }
                    ParsedCell::Str(s) => {
                        data.extend_from_slice(s.as_bytes());
                        if let Some(ref mut bm) = validity {
                            set_bit(bm, i);
                        }
                    }
                    ParsedCell::Int(v) => {
                        data.extend_from_slice(int_buf.format(*v).as_bytes());
                        if let Some(ref mut bm) = validity {
                            set_bit(bm, i);
                        }
                    }
                    ParsedCell::Float(v) => {
                        if v.is_finite() {
                            data.extend_from_slice(flt_buf.format_finite(*v).as_bytes());
                        } else {
                            data.extend_from_slice(v.to_string().as_bytes());
                        }
                        if let Some(ref mut bm) = validity {
                            set_bit(bm, i);
                        }
                    }
                    ParsedCell::Bool(b) => {
                        data.extend_from_slice(if *b { b"true" } else { b"false" });
                        if let Some(ref mut bm) = validity {
                            set_bit(bm, i);
                        }
                    }
                    ParsedCell::Date(dt) => {
                        iso_buf.clear();
                        dt.format_iso(&mut iso_buf);
                        data.extend_from_slice(iso_buf.as_bytes());
                        if let Some(ref mut bm) = validity {
                            set_bit(bm, i);
                        }
                    }
                }
                offsets_u64.push(data.len());
            }

            if data.len() <= i32::MAX as usize {
                let offsets: Vec<i32> = offsets_u64.into_iter().map(|o| o as i32).collect();
                ArrowColBuffer::Utf8 {
                    offsets,
                    data,
                    validity,
                    null_count,
                }
            } else {
                let offsets: Vec<i64> = offsets_u64.into_iter().map(|o| o as i64).collect();
                ArrowColBuffer::LargeUtf8 {
                    offsets,
                    data,
                    validity,
                    null_count,
                }
            }
        }
    }
}

/// Build an `ArrowTableData` completely off-GIL (parallel across columns via `rayon` for large sheets).
pub fn rows_to_arrow_table(
    rows: &[ParsedRow],
    width: usize,
    header: bool,
    sst: &SharedStrings,
) -> ArrowTableData {
    if rows.is_empty() || width == 0 {
        return ArrowTableData {
            names: Vec::new(),
            columns: Vec::new(),
            num_rows: 0,
        };
    }

    let (names, data_rows): (Vec<String>, &[ParsedRow]) = if header {
        let mut names = Vec::with_capacity(width);
        for c in 0..width {
            let cell = rows[0].cells.get(c).unwrap_or(&ParsedCell::Empty);
            let s = cell_to_header_string(cell, Some(sst));
            names.push(if s.is_empty() { format!("col_{c}") } else { s });
        }
        (names, &rows[1..])
    } else {
        ((0..width).map(|c| format!("col_{c}")).collect(), rows)
    };

    let num_rows = data_rows.len();
    let columns: Vec<ArrowColBuffer> = if width >= 4 && num_rows >= 4096 {
        (0..width)
            .into_par_iter()
            .map(|c| build_arrow_column(data_rows, c, sst))
            .collect()
    } else {
        (0..width)
            .map(|c| build_arrow_column(data_rows, c, sst))
            .collect()
    };

    ArrowTableData {
        names,
        columns,
        num_rows,
    }
}

// ---------------------------------------------------------------------------
// ArrowSchema & ArrowArray constructors + release callbacks
// ---------------------------------------------------------------------------

#[allow(clippy::vec_box)]
struct SchemaPrivate {
    _name: CString,
    _children_boxes: Vec<Box<ArrowSchema>>,
    _children_ptrs: Vec<*mut ArrowSchema>,
}

unsafe extern "C" fn release_schema(schema: *mut ArrowSchema) {
    if schema.is_null() {
        return;
    }
    let s = &mut *schema;
    if s.release.is_none() {
        return;
    }
    if !s.private_data.is_null() {
        let priv_data = Box::from_raw(s.private_data.cast::<SchemaPrivate>());
        for mut child in priv_data._children_boxes {
            if let Some(rel) = child.release {
                rel(&mut *child);
            }
        }
    }
    s.release = None;
    s.private_data = ptr::null_mut();
}

fn build_struct_schema(names: &[String], formats: &[&'static CStr]) -> ArrowSchema {
    let mut children_boxes = Vec::with_capacity(names.len());
    let mut children_ptrs = Vec::with_capacity(names.len());

    for (name, &fmt) in names.iter().zip(formats.iter()) {
        let cname = CString::new(name.replace('\0', "")).unwrap_or_else(|_| CString::new("col").unwrap());
        let name_ptr = cname.as_ptr();
        let priv_data = Box::new(SchemaPrivate {
            _name: cname,
            _children_boxes: Vec::new(),
            _children_ptrs: Vec::new(),
        });
        let mut child = Box::new(ArrowSchema {
            format: fmt.as_ptr(),
            name: name_ptr,
            metadata: ptr::null(),
            flags: ARROW_FLAG_NULLABLE,
            n_children: 0,
            children: ptr::null_mut(),
            dictionary: ptr::null_mut(),
            release: Some(release_schema),
            private_data: Box::into_raw(priv_data).cast(),
        });
        children_ptrs.push(&mut *child as *mut ArrowSchema);
        children_boxes.push(child);
    }

    let n_children = children_ptrs.len() as i64;
    let children_ptr = if children_ptrs.is_empty() {
        ptr::null_mut()
    } else {
        children_ptrs.as_mut_ptr()
    };
    let root_name = CString::new("").unwrap();
    let root_name_ptr = root_name.as_ptr();
    let root_priv = Box::new(SchemaPrivate {
        _name: root_name,
        _children_boxes: children_boxes,
        _children_ptrs: children_ptrs,
    });

    ArrowSchema {
        format: c"+s".as_ptr(),
        name: root_name_ptr,
        metadata: ptr::null(),
        flags: 0,
        n_children,
        children: children_ptr,
        dictionary: ptr::null_mut(),
        release: Some(release_schema),
        private_data: Box::into_raw(root_priv).cast(),
    }
}

#[allow(clippy::vec_box)]
struct ArrayPrivate {
    _col: Option<ArrowColBuffer>,
    _buffers: Vec<*const c_void>,
    _children_boxes: Vec<Box<ArrowArray>>,
    _children_ptrs: Vec<*mut ArrowArray>,
}

unsafe extern "C" fn release_array(array: *mut ArrowArray) {
    if array.is_null() {
        return;
    }
    let a = &mut *array;
    if a.release.is_none() {
        return;
    }
    if !a.private_data.is_null() {
        let priv_data = Box::from_raw(a.private_data.cast::<ArrayPrivate>());
        for mut child in priv_data._children_boxes {
            if let Some(rel) = child.release {
                rel(&mut *child);
            }
        }
    }
    a.release = None;
    a.private_data = ptr::null_mut();
}

fn col_into_arrow_array(col: ArrowColBuffer) -> Box<ArrowArray> {
    let length = col.len() as i64;
    let (null_count, buffers): (i64, Vec<*const c_void>) = match &col {
        ArrowColBuffer::Null(n) => (*n as i64, Vec::new()),
        ArrowColBuffer::Int64 {
            values,
            validity,
            null_count,
        } => (
            *null_count as i64,
            vec![
                validity.as_ref().map_or(ptr::null(), |v| v.as_ptr().cast()),
                values.as_ptr().cast(),
            ],
        ),
        ArrowColBuffer::Float64 {
            values,
            validity,
            null_count,
        } => (
            *null_count as i64,
            vec![
                validity.as_ref().map_or(ptr::null(), |v| v.as_ptr().cast()),
                values.as_ptr().cast(),
            ],
        ),
        ArrowColBuffer::Bool {
            values,
            validity,
            null_count,
            ..
        } => (
            *null_count as i64,
            vec![
                validity.as_ref().map_or(ptr::null(), |v| v.as_ptr().cast()),
                values.as_ptr().cast(),
            ],
        ),
        ArrowColBuffer::Utf8 {
            offsets,
            data,
            validity,
            null_count,
        } => (
            *null_count as i64,
            vec![
                validity.as_ref().map_or(ptr::null(), |v| v.as_ptr().cast()),
                offsets.as_ptr().cast(),
                data.as_ptr().cast(),
            ],
        ),
        ArrowColBuffer::LargeUtf8 {
            offsets,
            data,
            validity,
            null_count,
        } => (
            *null_count as i64,
            vec![
                validity.as_ref().map_or(ptr::null(), |v| v.as_ptr().cast()),
                offsets.as_ptr().cast(),
                data.as_ptr().cast(),
            ],
        ),
        ArrowColBuffer::Date32 {
            values,
            validity,
            null_count,
        } => (
            *null_count as i64,
            vec![
                validity.as_ref().map_or(ptr::null(), |v| v.as_ptr().cast()),
                values.as_ptr().cast(),
            ],
        ),
        ArrowColBuffer::TimestampUs {
            values,
            validity,
            null_count,
        } => (
            *null_count as i64,
            vec![
                validity.as_ref().map_or(ptr::null(), |v| v.as_ptr().cast()),
                values.as_ptr().cast(),
            ],
        ),
    };

    let n_buffers = buffers.len() as i64;
    let mut priv_data = Box::new(ArrayPrivate {
        _col: Some(col),
        _buffers: buffers,
        _children_boxes: Vec::new(),
        _children_ptrs: Vec::new(),
    });
    let buffers_ptr = if priv_data._buffers.is_empty() {
        ptr::null_mut()
    } else {
        priv_data._buffers.as_mut_ptr()
    };

    Box::new(ArrowArray {
        length,
        null_count,
        offset: 0,
        n_buffers,
        n_children: 0,
        buffers: buffers_ptr,
        children: ptr::null_mut(),
        dictionary: ptr::null_mut(),
        release: Some(release_array),
        private_data: Box::into_raw(priv_data).cast(),
    })
}

fn table_into_struct_array(columns: Vec<ArrowColBuffer>, num_rows: usize) -> ArrowArray {
    let mut children_boxes: Vec<Box<ArrowArray>> = columns.into_iter().map(col_into_arrow_array).collect();
    let children_ptrs: Vec<*mut ArrowArray> = children_boxes
        .iter_mut()
        .map(|b| &mut **b as *mut ArrowArray)
        .collect();
    let n_children = children_ptrs.len() as i64;
    let mut priv_data = Box::new(ArrayPrivate {
        _col: None,
        _buffers: vec![ptr::null()],
        _children_boxes: children_boxes,
        _children_ptrs: children_ptrs,
    });
    let buffers_ptr = priv_data._buffers.as_mut_ptr();
    let children_ptr = if priv_data._children_ptrs.is_empty() {
        ptr::null_mut()
    } else {
        priv_data._children_ptrs.as_mut_ptr()
    };

    ArrowArray {
        length: num_rows as i64,
        null_count: 0,
        offset: 0,
        n_buffers: 1,
        n_children,
        buffers: buffers_ptr,
        children: children_ptr,
        dictionary: ptr::null_mut(),
        release: Some(release_array),
        private_data: Box::into_raw(priv_data).cast(),
    }
}

struct StreamPrivate {
    names: Vec<String>,
    formats: Vec<&'static CStr>,
    batch: Option<(Vec<ArrowColBuffer>, usize)>,
}

unsafe extern "C" fn stream_get_schema(
    stream: *mut ArrowArrayStream,
    out: *mut ArrowSchema,
) -> c_int {
    if stream.is_null() || out.is_null() {
        return EINVAL;
    }
    let priv_data = &*(*stream).private_data.cast::<StreamPrivate>();
    ptr::write(out, build_struct_schema(&priv_data.names, &priv_data.formats));
    0
}

unsafe extern "C" fn stream_get_next(
    stream: *mut ArrowArrayStream,
    out: *mut ArrowArray,
) -> c_int {
    if stream.is_null() || out.is_null() {
        return EINVAL;
    }
    let priv_data = &mut *(*stream).private_data.cast::<StreamPrivate>();
    if let Some((cols, num_rows)) = priv_data.batch.take() {
        ptr::write(out, table_into_struct_array(cols, num_rows));
    } else {
        // End of stream: release == None
        ptr::write(
            out,
            ArrowArray {
                length: 0,
                null_count: 0,
                offset: 0,
                n_buffers: 0,
                n_children: 0,
                buffers: ptr::null_mut(),
                children: ptr::null_mut(),
                dictionary: ptr::null_mut(),
                release: None,
                private_data: ptr::null_mut(),
            },
        );
    }
    0
}

unsafe extern "C" fn stream_get_last_error(_stream: *mut ArrowArrayStream) -> *const c_char {
    ptr::null()
}

unsafe extern "C" fn stream_release(stream: *mut ArrowArrayStream) {
    if stream.is_null() {
        return;
    }
    let s = &mut *stream;
    if s.release.is_none() {
        return;
    }
    if !s.private_data.is_null() {
        let _ = Box::from_raw(s.private_data.cast::<StreamPrivate>());
    }
    s.release = None;
    s.private_data = ptr::null_mut();
}

fn capsule_destroy_stream(mut stream: ArrowArrayStream, _ctx: *mut c_void) {
    if let Some(rel) = stream.release {
        unsafe { rel(&mut stream) };
    }
}

fn capsule_destroy_schema(mut schema: ArrowSchema, _ctx: *mut c_void) {
    if let Some(rel) = schema.release {
        unsafe { rel(&mut schema) };
    }
}

/// Zero-copy Arrow PyCapsule container returned by `SheetReader.read_arrow()`.
/// Directly consumable by `pyarrow.table(...)`, `polars.from_arrow(...)`, and DuckDB.
#[pyclass(name = "ArrowTable")]
pub struct PyArrowTable {
    names: Vec<String>,
    formats: Vec<&'static CStr>,
    num_rows: usize,
    data: Mutex<Option<ArrowTableData>>,
}

impl PyArrowTable {
    pub fn from_data(table: ArrowTableData) -> Self {
        let names = table.names.clone();
        let formats = table.columns.iter().map(ArrowColBuffer::format_str).collect();
        let num_rows = table.num_rows;
        Self {
            names,
            formats,
            num_rows,
            data: Mutex::new(Some(table)),
        }
    }
}

#[pymethods]
impl PyArrowTable {
    #[getter]
    fn num_rows(&self) -> usize {
        self.num_rows
    }

    #[getter]
    fn num_columns(&self) -> usize {
        self.names.len()
    }

    #[getter]
    fn column_names(&self) -> Vec<String> {
        self.names.clone()
    }

    fn __arrow_c_schema__<'py>(&self, py: Python<'py>) -> PyResult<Bound<'py, PyCapsule>> {
        let schema = build_struct_schema(&self.names, &self.formats);
        PyCapsule::new_with_value_and_destructor(
            py,
            schema,
            c"arrow_schema",
            capsule_destroy_schema,
        )
    }

    #[pyo3(signature = (requested_schema=None))]
    fn __arrow_c_stream__<'py>(
        &self,
        py: Python<'py>,
        requested_schema: Option<&Bound<'py, PyAny>>,
    ) -> PyResult<Bound<'py, PyCapsule>> {
        let _ = requested_schema;
        let table = self
            .data
            .lock()
            .map_err(|_| TurboError::value("ArrowTable lock poisoned"))?
            .take()
            .ok_or_else(|| PyValueError::new_err("ArrowTable stream has already been consumed"))?;

        let formats = table.columns.iter().map(ArrowColBuffer::format_str).collect();
        let priv_data = Box::new(StreamPrivate {
            names: table.names,
            formats,
            batch: Some((table.columns, table.num_rows)),
        });
        let stream = ArrowArrayStream {
            get_schema: Some(stream_get_schema),
            get_next: Some(stream_get_next),
            get_last_error: Some(stream_get_last_error),
            release: Some(stream_release),
            private_data: Box::into_raw(priv_data).cast(),
        };
        PyCapsule::new_with_value_and_destructor(
            py,
            stream,
            c"arrow_array_stream",
            capsule_destroy_stream,
        )
    }
}

// ---------------------------------------------------------------------------
// Importer: Arrow C Stream PyCapsule -> Vec<(String, ColumnData)>
// ---------------------------------------------------------------------------

struct SchemaGuard(ArrowSchema);
impl Drop for SchemaGuard {
    fn drop(&mut self) {
        if let Some(rel) = self.0.release {
            unsafe { rel(&mut self.0) };
        }
    }
}

struct ArrayGuard(ArrowArray);
impl Drop for ArrayGuard {
    fn drop(&mut self) {
        if let Some(rel) = self.0.release {
            unsafe { rel(&mut self.0) };
        }
    }
}

/// Consume an `arrow_array_stream` PyCapsule (from Polars, PyArrow, DuckDB, Pandas) into `ColumnData`.
pub fn extract_columns_from_arrow_stream(
    capsule: &Bound<'_, PyCapsule>,
    native_dates: bool,
) -> Result<Vec<(String, ColumnData)>> {
    let stream_ptr = capsule
        .pointer_checked(Some(c"arrow_array_stream"))
        .map_err(|e| TurboError::value(format!("Invalid arrow_array_stream capsule: {e}")))?
        .cast::<ArrowArrayStream>();

    unsafe {
        let stream = stream_ptr.as_ptr();
        let get_schema = (*stream)
            .get_schema
            .ok_or_else(|| TurboError::value("Arrow stream has already been released"))?;
        let get_next = (*stream)
            .get_next
            .ok_or_else(|| TurboError::value("Arrow stream missing get_next"))?;

        let mut schema = std::mem::zeroed::<ArrowSchema>();
        if get_schema(stream, &mut schema) != 0 {
            return Err(TurboError::value("Arrow stream get_schema failed"));
        }
        let schema_guard = SchemaGuard(schema);
        let ncols = schema_guard.0.n_children as usize;
        let mut col_meta: Vec<(String, String)> = Vec::with_capacity(ncols);
        for c in 0..ncols {
            let child = &*(*schema_guard.0.children.add(c));
            let name = if child.name.is_null() {
                format!("col_{c}")
            } else {
                CStr::from_ptr(child.name).to_string_lossy().into_owned()
            };
            let fmt = if child.format.is_null() {
                String::new()
            } else {
                CStr::from_ptr(child.format).to_string_lossy().into_owned()
            };
            col_meta.push((name, fmt));
        }

        // Accumulate across one or more record batches
        let mut acc: Vec<Option<ColumnData>> = (0..ncols).map(|_| None).collect();
        loop {
            let mut batch = std::mem::zeroed::<ArrowArray>();
            if get_next(stream, &mut batch) != 0 {
                return Err(TurboError::value("Arrow stream get_next failed"));
            }
            if batch.release.is_none() {
                break;
            }
            let batch_guard = ArrayGuard(batch);
            if batch_guard.0.length == 0 {
                continue;
            }
            for (c, (_, fmt)) in col_meta.iter().enumerate() {
                let arr = &*(*batch_guard.0.children.add(c));
                append_arrow_array(&mut acc[c], arr, fmt, native_dates)?;
            }
        }

        let mut out = Vec::with_capacity(ncols);
        for (c, (name, _)) in col_meta.into_iter().enumerate() {
            let col = acc[c].take().unwrap_or_else(|| ColumnData::Ints(Vec::new()));
            out.push((name, col));
        }
        Ok(out)
    }
}

#[inline]
unsafe fn is_valid(arr: &ArrowArray, logical_idx: usize) -> bool {
    if arr.null_count == 0 || arr.n_buffers == 0 {
        return true;
    }
    let bm_ptr = *arr.buffers;
    if bm_ptr.is_null() {
        return true;
    }
    let phys = logical_idx + arr.offset as usize;
    let byte = *bm_ptr.cast::<u8>().add(phys >> 3);
    (byte & (1 << (phys & 7))) != 0
}

unsafe fn append_arrow_array(
    slot: &mut Option<ColumnData>,
    arr: &ArrowArray,
    fmt: &str,
    native_dates: bool,
) -> Result<()> {
    let len = arr.length as usize;
    let off = arr.offset as usize;
    let has_nulls = arr.null_count != 0 && arr.n_buffers > 0 && !(*arr.buffers).is_null();

    match fmt {
        "n" => match slot {
            None => *slot = Some(ColumnData::OptBools(vec![None; len])),
            Some(ColumnData::OptBools(v)) => v.resize(v.len() + len, None),
            _ => return Err(TurboError::value("Mismatched batch types in Arrow stream")),
        },
        "l" => append_int_prim::<i64>(slot, arr, len, off, has_nulls, |x| x),
        "i" => append_int_prim::<i32>(slot, arr, len, off, has_nulls, i64::from),
        "s" => append_int_prim::<i16>(slot, arr, len, off, has_nulls, i64::from),
        "c" => append_int_prim::<i8>(slot, arr, len, off, has_nulls, i64::from),
        "I" => append_int_prim::<u32>(slot, arr, len, off, has_nulls, i64::from),
        "S" => append_int_prim::<u16>(slot, arr, len, off, has_nulls, i64::from),
        "C" => append_int_prim::<u8>(slot, arr, len, off, has_nulls, i64::from),
        "g" => append_float_prim::<f64>(slot, arr, len, off, has_nulls, |x| x),
        "f" => append_float_prim::<f32>(slot, arr, len, off, has_nulls, f64::from),
        "b" => {
            let vals_ptr = (*arr.buffers.add(1)).cast::<u8>();
            let bitmap_bytes = std::slice::from_raw_parts(vals_ptr, (off + len).div_ceil(8));
            if !has_nulls && !matches!(slot, Some(ColumnData::OptBools(_))) {
                let dst = match slot {
                    Some(ColumnData::Bools(v)) => v,
                    None => {
                        *slot = Some(ColumnData::Bools(Vec::with_capacity(len)));
                        match slot.as_mut().unwrap() {
                            ColumnData::Bools(v) => v,
                            _ => unreachable!(),
                        }
                    }
                    _ => return Err(TurboError::value("Mismatched bool batch in Arrow stream")),
                };
                for i in 0..len {
                    dst.push(get_bit(bitmap_bytes, off + i));
                }
            } else {
                let dst = ensure_opt_bools(slot, len);
                for i in 0..len {
                    if is_valid(arr, i) {
                        dst.push(Some(get_bit(bitmap_bytes, off + i)));
                    } else {
                        dst.push(None);
                    }
                }
            }
        }
        "u" => {
            let offsets = std::slice::from_raw_parts((*arr.buffers.add(1)).cast::<i32>(), off + len + 1);
            let data_ptr = (*arr.buffers.add(2)).cast::<u8>();
            let arena = ensure_string_arena(slot, len);
            for i in 0..len {
                if !is_valid(arr, i) {
                    arena.push_none();
                } else {
                    let s = offsets[off + i] as usize;
                    let e = offsets[off + i + 1] as usize;
                    let slice = std::slice::from_raw_parts(data_ptr.add(s), e - s);
                    arena.push(&String::from_utf8_lossy(slice));
                }
            }
        }
        "U" => {
            let offsets = std::slice::from_raw_parts((*arr.buffers.add(1)).cast::<i64>(), off + len + 1);
            let data_ptr = (*arr.buffers.add(2)).cast::<u8>();
            let arena = ensure_string_arena(slot, len);
            for i in 0..len {
                if !is_valid(arr, i) {
                    arena.push_none();
                } else {
                    let s = offsets[off + i] as usize;
                    let e = offsets[off + i + 1] as usize;
                    let slice = std::slice::from_raw_parts(data_ptr.add(s), e - s);
                    arena.push(&String::from_utf8_lossy(slice));
                }
            }
        }
        "vu" => {
            // Arrow Utf8View: buffer 1 = 16-byte view structs, buffers 2.. = variadic data buffers
            #[repr(C)]
            #[derive(Clone, Copy)]
            struct View {
                len: i32,
                prefix: [u8; 4],
                buf_idx: i32,
                offset: i32,
            }
            let views = std::slice::from_raw_parts((*arr.buffers.add(1)).cast::<View>(), off + len);
            let arena = ensure_string_arena(slot, len);
            for i in 0..len {
                if !is_valid(arr, i) {
                    arena.push_none();
                } else {
                    let v = views[off + i];
                    let slen = v.len as usize;
                    if slen <= 12 {
                        let inline = std::slice::from_raw_parts(
                            (&v as *const View).cast::<u8>().add(4),
                            slen,
                        );
                        arena.push(&String::from_utf8_lossy(inline));
                    } else {
                        let data_buf = (*arr.buffers.add(2 + v.buf_idx as usize)).cast::<u8>();
                        let slice = std::slice::from_raw_parts(data_buf.add(v.offset as usize), slen);
                        arena.push(&String::from_utf8_lossy(slice));
                    }
                }
            }
        }
        "tdD" => {
            let days = std::slice::from_raw_parts((*arr.buffers.add(1)).cast::<i32>(), off + len);
            if native_dates {
                let dst = ensure_dates(slot, len);
                for i in 0..len {
                    if !is_valid(arr, i) {
                        dst.push(None);
                    } else {
                        let (y, m, d) = civil_from_days(days[off + i] as i64);
                        dst.push(Some(date_to_excel_serial(y, m, d)));
                    }
                }
            } else {
                let arena = ensure_string_arena(slot, len);
                let mut iso = String::with_capacity(16);
                for i in 0..len {
                    if !is_valid(arr, i) {
                        arena.push_none();
                    } else {
                        let (y, m, d) = civil_from_days(days[off + i] as i64);
                        iso.clear();
                        ExcelDateTime::Date { year: y, month: m, day: d }.format_iso(&mut iso);
                        arena.push(&iso);
                    }
                }
            }
        }
        f if f.starts_with("ts") => {
            let scale_us: i64 = match f.as_bytes().get(2) {
                Some(b's') => 1_000_000,
                Some(b'm') => 1_000,
                Some(b'u') => 1,
                Some(b'n') => -1_000, // divide by 1000
                _ => return Err(TurboError::value(format!("Unsupported Arrow timestamp format: '{f}'"))),
            };
            let vals = std::slice::from_raw_parts((*arr.buffers.add(1)).cast::<i64>(), off + len);
            if native_dates {
                let dst = ensure_datetimes(slot, len);
                for i in 0..len {
                    if !is_valid(arr, i) {
                        dst.push(None);
                    } else {
                        let us = if scale_us > 0 {
                            vals[off + i].saturating_mul(scale_us)
                        } else {
                            vals[off + i].div_euclid(-scale_us)
                        };
                        let days = us.div_euclid(86_400_000_000);
                        let rem_us = us.rem_euclid(86_400_000_000) as f64;
                        let (y, m, d) = civil_from_days(days);
                        let ser = date_to_excel_serial(y, m, d) as f64 + rem_us / 86_400_000_000.0;
                        dst.push(Some(ser));
                    }
                }
            } else {
                let arena = ensure_string_arena(slot, len);
                let mut iso = String::with_capacity(26);
                for i in 0..len {
                    if !is_valid(arr, i) {
                        arena.push_none();
                    } else {
                        let us = if scale_us > 0 {
                            vals[off + i].saturating_mul(scale_us)
                        } else {
                            vals[off + i].div_euclid(-scale_us)
                        };
                        let days = us.div_euclid(86_400_000_000);
                        let rem_us = us.rem_euclid(86_400_000_000) as u64;
                        let (y, m, d) = civil_from_days(days);
                        let total_secs = rem_us / 1_000_000;
                        let dt = ExcelDateTime::DateTime {
                            year: y,
                            month: m,
                            day: d,
                            hour: (total_secs / 3600) as u8,
                            minute: ((total_secs % 3600) / 60) as u8,
                            second: (total_secs % 60) as u8,
                            microsecond: (rem_us % 1_000_000) as u32,
                        };
                        iso.clear();
                        dt.format_iso(&mut iso);
                        arena.push(&iso);
                    }
                }
            }
        }
        other => {
            return Err(TurboError::value(format!(
                "Unsupported Arrow column format '{other}'"
            )));
        }
    }
    Ok(())
}

unsafe fn append_int_prim<T: Copy>(
    slot: &mut Option<ColumnData>,
    arr: &ArrowArray,
    len: usize,
    off: usize,
    has_nulls: bool,
    conv: fn(T) -> i64,
) {
    let vals = std::slice::from_raw_parts((*arr.buffers.add(1)).cast::<T>(), off + len);
    if !has_nulls && !matches!(slot, Some(ColumnData::OptInts(_))) {
        let dst = match slot {
            Some(ColumnData::Ints(v)) => v,
            None => {
                *slot = Some(ColumnData::Ints(Vec::with_capacity(len)));
                match slot.as_mut().unwrap() {
                    ColumnData::Ints(v) => v,
                    _ => unreachable!(),
                }
            }
            _ => unreachable!(),
        };
        dst.extend(vals[off..off + len].iter().map(|&x| conv(x)));
    } else {
        if let Some(ColumnData::Ints(prev)) = slot.take() {
            let mut opt = Vec::with_capacity(prev.len() + len);
            opt.extend(prev.into_iter().map(Some));
            *slot = Some(ColumnData::OptInts(opt));
        } else if slot.is_none() {
            *slot = Some(ColumnData::OptInts(Vec::with_capacity(len)));
        }
        let ColumnData::OptInts(dst) = slot.as_mut().unwrap() else {
            unreachable!()
        };
        for i in 0..len {
            if is_valid(arr, i) {
                dst.push(Some(conv(vals[off + i])));
            } else {
                dst.push(None);
            }
        }
    }
}

unsafe fn append_float_prim<T: Copy>(
    slot: &mut Option<ColumnData>,
    arr: &ArrowArray,
    len: usize,
    off: usize,
    has_nulls: bool,
    conv: fn(T) -> f64,
) {
    let vals = std::slice::from_raw_parts((*arr.buffers.add(1)).cast::<T>(), off + len);
    if !has_nulls && !matches!(slot, Some(ColumnData::OptFloats(_))) {
        let dst = match slot {
            Some(ColumnData::Floats(v)) => v,
            None => {
                *slot = Some(ColumnData::Floats(Vec::with_capacity(len)));
                match slot.as_mut().unwrap() {
                    ColumnData::Floats(v) => v,
                    _ => unreachable!(),
                }
            }
            _ => unreachable!(),
        };
        dst.extend(vals[off..off + len].iter().map(|&x| conv(x)));
    } else {
        if let Some(ColumnData::Floats(prev)) = slot.take() {
            let mut opt = Vec::with_capacity(prev.len() + len);
            opt.extend(prev.into_iter().map(Some));
            *slot = Some(ColumnData::OptFloats(opt));
        } else if slot.is_none() {
            *slot = Some(ColumnData::OptFloats(Vec::with_capacity(len)));
        }
        let ColumnData::OptFloats(dst) = slot.as_mut().unwrap() else {
            unreachable!()
        };
        for i in 0..len {
            if is_valid(arr, i) {
                dst.push(Some(conv(vals[off + i])));
            } else {
                dst.push(None);
            }
        }
    }
}

fn ensure_opt_bools(slot: &mut Option<ColumnData>, add_len: usize) -> &mut Vec<Option<bool>> {
    if let Some(ColumnData::Bools(prev)) = slot.take() {
        let mut opt = Vec::with_capacity(prev.len() + add_len);
        opt.extend(prev.into_iter().map(Some));
        *slot = Some(ColumnData::OptBools(opt));
    } else if slot.is_none() {
        *slot = Some(ColumnData::OptBools(Vec::with_capacity(add_len)));
    }
    match slot.as_mut().unwrap() {
        ColumnData::OptBools(v) => v,
        _ => unreachable!(),
    }
}

fn ensure_string_arena(slot: &mut Option<ColumnData>, add_len: usize) -> &mut StringArena {
    if slot.is_none() {
        *slot = Some(ColumnData::Strings(StringArena::with_capacity(add_len, 16)));
    }
    match slot.as_mut().unwrap() {
        ColumnData::Strings(a) => a,
        _ => unreachable!(),
    }
}

fn ensure_dates(slot: &mut Option<ColumnData>, add_len: usize) -> &mut Vec<Option<i64>> {
    if slot.is_none() {
        *slot = Some(ColumnData::Dates(Vec::with_capacity(add_len)));
    }
    match slot.as_mut().unwrap() {
        ColumnData::Dates(v) => v,
        _ => unreachable!(),
    }
}

fn ensure_datetimes(slot: &mut Option<ColumnData>, add_len: usize) -> &mut Vec<Option<f64>> {
    if slot.is_none() {
        *slot = Some(ColumnData::DateTimes(Vec::with_capacity(add_len)));
    }
    match slot.as_mut().unwrap() {
        ColumnData::DateTimes(v) => v,
        _ => unreachable!(),
    }
}
