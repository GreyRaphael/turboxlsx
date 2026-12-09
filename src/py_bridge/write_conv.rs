use crate::arrow_ffi::extract_columns_from_arrow_stream;
use crate::error::TurboError;
use crate::util::date::{date_to_excel_serial, datetime_to_excel_serial, ExcelDateTime};
use crate::writer::column::{CellValue, ColumnData, StringArena};
use crate::writer::xml_gen::{
    normalize_tab_color, write_cell_bool, write_cell_date_serial, write_cell_datetime_serial,
    write_cell_float, write_cell_int, write_cell_str, NanPolicy, SheetOptions, SstBuilder,
    StreamingSheetState,
};
use crate::writer::WorkbookWriter;
use pyo3::buffer::{ElementType, PyUntypedBuffer};
use pyo3::exceptions::{PyTypeError, PyValueError};
use pyo3::prelude::*;
use pyo3::types::{
    PyBool, PyByteArray, PyBytes, PyCapsule, PyDate, PyDateAccess, PyDateTime, PyDict, PyFloat,
    PyInt, PyList, PyString, PyTimeAccess, PyTuple,
};
use std::path::PathBuf;
use std::sync::{Arc, Mutex};

fn parse_nan_policy(s: &str) -> PyResult<NanPolicy> {
    match s {
        "empty" => Ok(NanPolicy::Empty),
        "error" => Ok(NanPolicy::Error),
        _ => Err(PyValueError::new_err(format!(
            "Invalid nan_policy '{s}', expected 'empty' or 'error'"
        ))),
    }
}

/// Format a Python `datetime.datetime` or `datetime.date` into an ISO-8601 string.
#[inline]
fn try_format_py_date(obj: &Bound<'_, PyAny>, out: &mut String) -> PyResult<bool> {
    if let Ok(dt) = obj.cast::<PyDateTime>() {
        let val = ExcelDateTime::DateTime {
            year: dt.get_year(),
            month: dt.get_month(),
            day: dt.get_day(),
            hour: dt.get_hour(),
            minute: dt.get_minute(),
            second: dt.get_second(),
            microsecond: dt.get_microsecond(),
        };
        val.format_iso(out);
        return Ok(true);
    }
    if let Ok(d) = obj.cast::<PyDate>() {
        let val = ExcelDateTime::Date {
            year: d.get_year(),
            month: d.get_month(),
            day: d.get_day(),
        };
        val.format_iso(out);
        return Ok(true);
    }
    Ok(false)
}

enum PyDateVal {
    Date(i64),
    DateTime(f64),
}

#[inline]
fn try_extract_py_date_serial(obj: &Bound<'_, PyAny>) -> PyResult<Option<PyDateVal>> {
    if let Ok(dt) = obj.cast::<PyDateTime>() {
        return Ok(Some(PyDateVal::DateTime(datetime_to_excel_serial(
            dt.get_year(),
            dt.get_month(),
            dt.get_day(),
            dt.get_hour(),
            dt.get_minute(),
            dt.get_second(),
            dt.get_microsecond(),
        ))));
    }
    if let Ok(d) = obj.cast::<PyDate>() {
        return Ok(Some(PyDateVal::Date(date_to_excel_serial(
            d.get_year(),
            d.get_month(),
            d.get_day(),
        ))));
    }
    Ok(None)
}

#[inline]
fn extract_cell_value(obj: &Bound<'_, PyAny>, native_dates: bool) -> PyResult<CellValue> {
    if obj.is_none() {
        return Ok(CellValue::Empty);
    }
    if let Ok(b) = obj.cast::<PyBool>() {
        return Ok(CellValue::Bool(b.is_true()));
    }
    if let Ok(i) = obj.cast::<PyInt>() {
        return match i.extract::<i64>() {
            Ok(v) => Ok(CellValue::Int(v)),
            Err(_) => Ok(CellValue::Float(i.extract::<f64>()?)),
        };
    }
    if let Ok(f) = obj.cast::<PyFloat>() {
        return Ok(CellValue::Float(f.value()));
    }
    if let Ok(s) = obj.cast::<PyString>() {
        return Ok(CellValue::Str(s.to_str()?.to_owned()));
    }
    if native_dates {
        if let Some(dv) = try_extract_py_date_serial(obj)? {
            return Ok(match dv {
                PyDateVal::Date(s) => CellValue::Date(s),
                PyDateVal::DateTime(s) => CellValue::DateTime(s),
            });
        }
    } else {
        let mut iso = String::with_capacity(26);
        if try_format_py_date(obj, &mut iso)? {
            return Ok(CellValue::Str(iso));
        }
    }
    Err(PyTypeError::new_err(format!(
        "Unsupported cell value type: {}",
        obj.get_type().name()?
    )))
}

/// Try zero-copy 1D buffer extraction (NumPy ndarray, array.array, memoryview).
fn try_extract_buffer(py: Python<'_>, obj: &Bound<'_, PyAny>) -> PyResult<Option<ColumnData>> {
    if obj.is_instance_of::<PyString>()
        || obj.is_instance_of::<PyBytes>()
        || obj.is_instance_of::<PyByteArray>()
        || obj.is_instance_of::<PyList>()
        || obj.is_instance_of::<PyTuple>()
    {
        return Ok(None);
    }
    let Ok(buf) = PyUntypedBuffer::get(obj) else {
        return Ok(None);
    };
    if buf.dimensions() != 1 || !buf.is_c_contiguous() {
        return Ok(None);
    }
    let col = match ElementType::from_format(buf.format()) {
        ElementType::Float { bytes: 8 } => ColumnData::Floats(buf.into_typed::<f64>()?.to_vec(py)?),
        ElementType::Float { bytes: 4 } => ColumnData::Floats(
            buf.into_typed::<f32>()?
                .to_vec(py)?
                .into_iter()
                .map(f64::from)
                .collect(),
        ),
        ElementType::SignedInteger { bytes: 8 } => {
            ColumnData::Ints(buf.into_typed::<i64>()?.to_vec(py)?)
        }
        ElementType::SignedInteger { bytes: 4 } => ColumnData::Ints(
            buf.into_typed::<i32>()?
                .to_vec(py)?
                .into_iter()
                .map(i64::from)
                .collect(),
        ),
        ElementType::SignedInteger { bytes: 2 } => ColumnData::Ints(
            buf.into_typed::<i16>()?
                .to_vec(py)?
                .into_iter()
                .map(i64::from)
                .collect(),
        ),
        ElementType::SignedInteger { bytes: 1 } => ColumnData::Ints(
            buf.into_typed::<i8>()?
                .to_vec(py)?
                .into_iter()
                .map(i64::from)
                .collect(),
        ),
        ElementType::UnsignedInteger { bytes: 4 } => ColumnData::Ints(
            buf.into_typed::<u32>()?
                .to_vec(py)?
                .into_iter()
                .map(i64::from)
                .collect(),
        ),
        ElementType::UnsignedInteger { bytes: 2 } => ColumnData::Ints(
            buf.into_typed::<u16>()?
                .to_vec(py)?
                .into_iter()
                .map(i64::from)
                .collect(),
        ),
        ElementType::UnsignedInteger { bytes: 1 } => ColumnData::Ints(
            buf.into_typed::<u8>()?
                .to_vec(py)?
                .into_iter()
                .map(i64::from)
                .collect(),
        ),
        ElementType::Bool => {
            let len = buf.item_count();
            let raw = if len == 0 {
                &[][..]
            } else {
                // SAFETY: 1D C-contiguous bool buffer has `item_count()` bytes.
                unsafe { std::slice::from_raw_parts(buf.buf_ptr() as *const u8, len) }
            };
            ColumnData::Bools(raw.iter().map(|&b| b != 0).collect())
        }
        _ => return Ok(None),
    };
    Ok(Some(col))
}

/// Extract a Python sequence/buffer into compact typed `ColumnData`.
pub fn extract_column(
    py: Python<'_>,
    obj: &Bound<'_, PyAny>,
    native_dates: bool,
) -> PyResult<ColumnData> {
    if let Some(col) = try_extract_buffer(py, obj)? {
        return Ok(col);
    }

    if let Ok(list) = obj.cast::<PyList>() {
        return extract_from_iter(list.iter(), list.len(), native_dates);
    }
    if let Ok(tup) = obj.cast::<PyTuple>() {
        return extract_from_iter(tup.iter(), tup.len(), native_dates);
    }
    let iter = obj.try_iter()?;
    let hint = obj.len().unwrap_or(0);
    extract_from_iter(iter, hint, native_dates)
}

trait ItemResult<'py> {
    fn into_bound(self) -> PyResult<Bound<'py, PyAny>>;
}

impl<'py> ItemResult<'py> for Bound<'py, PyAny> {
    #[inline]
    fn into_bound(self) -> PyResult<Bound<'py, PyAny>> {
        Ok(self)
    }
}

impl<'py> ItemResult<'py> for PyResult<Bound<'py, PyAny>> {
    #[inline]
    fn into_bound(self) -> PyResult<Bound<'py, PyAny>> {
        self
    }
}

enum Builder {
    Empty(usize), // count of leading Nones seen so far
    Ints(Vec<i64>),
    OptInts(Vec<Option<i64>>),
    Floats(Vec<f64>),
    OptFloats(Vec<Option<f64>>),
    Bools(Vec<bool>),
    OptBools(Vec<Option<bool>>),
    Dates(Vec<Option<i64>>),
    DateTimes(Vec<Option<f64>>),
    Strings(StringArena),
    Mixed(Vec<CellValue>),
}

impl Builder {
    fn push(&mut self, obj: &Bound<'_, PyAny>, cap_hint: usize, native_dates: bool) -> PyResult<()> {
        if obj.is_none() {
            match self {
                Self::Empty(n) => *n += 1,
                Self::Ints(v) => {
                    let mut opt = Vec::with_capacity(v.len().max(cap_hint));
                    opt.extend(v.iter().map(|&x| Some(x)));
                    opt.push(None);
                    *self = Self::OptInts(opt);
                }
                Self::OptInts(v) => v.push(None),
                Self::Floats(v) => {
                    let mut opt = Vec::with_capacity(v.len().max(cap_hint));
                    opt.extend(v.iter().map(|&x| Some(x)));
                    opt.push(None);
                    *self = Self::OptFloats(opt);
                }
                Self::OptFloats(v) => v.push(None),
                Self::Bools(v) => {
                    let mut opt = Vec::with_capacity(v.len().max(cap_hint));
                    opt.extend(v.iter().map(|&x| Some(x)));
                    opt.push(None);
                    *self = Self::OptBools(opt);
                }
                Self::OptBools(v) => v.push(None),
                Self::Dates(v) => v.push(None),
                Self::DateTimes(v) => v.push(None),
                Self::Strings(a) => a.push_none(),
                Self::Mixed(v) => v.push(CellValue::Empty),
            }
            return Ok(());
        }

        // Fast typed paths matching the current builder state first
        match self {
            Self::Ints(v) => {
                if !obj.is_instance_of::<PyBool>() {
                    if let Ok(i) = obj.cast::<PyInt>() {
                        if let Ok(val) = i.extract::<i64>() {
                            v.push(val);
                            return Ok(());
                        }
                    }
                    if let Ok(f) = obj.cast::<PyFloat>() {
                        let mut flts = Vec::with_capacity(v.len().max(cap_hint));
                        flts.extend(v.iter().map(|&x| x as f64));
                        flts.push(f.value());
                        *self = Self::Floats(flts);
                        return Ok(());
                    }
                }
                self.promote_to_mixed(cap_hint);
                self.push(obj, cap_hint, native_dates)
            }
            Self::OptInts(v) => {
                if !obj.is_instance_of::<PyBool>() {
                    if let Ok(i) = obj.cast::<PyInt>() {
                        if let Ok(val) = i.extract::<i64>() {
                            v.push(Some(val));
                            return Ok(());
                        }
                    }
                    if let Ok(f) = obj.cast::<PyFloat>() {
                        let mut flts = Vec::with_capacity(v.len().max(cap_hint));
                        flts.extend(v.iter().map(|opt| opt.map(|x| x as f64)));
                        flts.push(Some(f.value()));
                        *self = Self::OptFloats(flts);
                        return Ok(());
                    }
                }
                self.promote_to_mixed(cap_hint);
                self.push(obj, cap_hint, native_dates)
            }
            Self::Floats(v) => {
                if let Ok(f) = obj.cast::<PyFloat>() {
                    v.push(f.value());
                    return Ok(());
                }
                if !obj.is_instance_of::<PyBool>() {
                    if let Ok(i) = obj.cast::<PyInt>() {
                        v.push(i.extract::<f64>()?);
                        return Ok(());
                    }
                }
                self.promote_to_mixed(cap_hint);
                self.push(obj, cap_hint, native_dates)
            }
            Self::OptFloats(v) => {
                if let Ok(f) = obj.cast::<PyFloat>() {
                    v.push(Some(f.value()));
                    return Ok(());
                }
                if !obj.is_instance_of::<PyBool>() {
                    if let Ok(i) = obj.cast::<PyInt>() {
                        v.push(Some(i.extract::<f64>()?));
                        return Ok(());
                    }
                }
                self.promote_to_mixed(cap_hint);
                self.push(obj, cap_hint, native_dates)
            }
            Self::Bools(v) => {
                if let Ok(b) = obj.cast::<PyBool>() {
                    v.push(b.is_true());
                    return Ok(());
                }
                self.promote_to_mixed(cap_hint);
                self.push(obj, cap_hint, native_dates)
            }
            Self::OptBools(v) => {
                if let Ok(b) = obj.cast::<PyBool>() {
                    v.push(Some(b.is_true()));
                    return Ok(());
                }
                self.promote_to_mixed(cap_hint);
                self.push(obj, cap_hint, native_dates)
            }
            Self::Dates(v) => {
                if let Some(dv) = try_extract_py_date_serial(obj)? {
                    match dv {
                        PyDateVal::Date(s) => {
                            v.push(Some(s));
                            return Ok(());
                        }
                        PyDateVal::DateTime(s) => {
                            let mut dts = Vec::with_capacity(v.len().max(cap_hint));
                            dts.extend(v.iter().map(|opt| opt.map(|x| x as f64)));
                            dts.push(Some(s));
                            *self = Self::DateTimes(dts);
                            return Ok(());
                        }
                    }
                }
                self.promote_to_mixed(cap_hint);
                self.push(obj, cap_hint, native_dates)
            }
            Self::DateTimes(v) => {
                if let Some(dv) = try_extract_py_date_serial(obj)? {
                    let s = match dv {
                        PyDateVal::Date(d) => d as f64,
                        PyDateVal::DateTime(dt) => dt,
                    };
                    v.push(Some(s));
                    return Ok(());
                }
                self.promote_to_mixed(cap_hint);
                self.push(obj, cap_hint, native_dates)
            }
            Self::Strings(a) => {
                if let Ok(s) = obj.cast::<PyString>() {
                    a.push(s.to_str()?);
                    return Ok(());
                }
                if !native_dates {
                    let mut iso = String::with_capacity(26);
                    if try_format_py_date(obj, &mut iso)? {
                        a.push(&iso);
                        return Ok(());
                    }
                }
                self.promote_to_mixed(cap_hint);
                self.push(obj, cap_hint, native_dates)
            }
            Self::Mixed(v) => {
                v.push(extract_cell_value(obj, native_dates)?);
                Ok(())
            }
            Self::Empty(leading_nones) => {
                let n = *leading_nones;
                if let Ok(b) = obj.cast::<PyBool>() {
                    if n == 0 {
                        let mut v = Vec::with_capacity(cap_hint);
                        v.push(b.is_true());
                        *self = Self::Bools(v);
                    } else {
                        let mut v = Vec::with_capacity(cap_hint.max(n + 1));
                        v.resize(n, None);
                        v.push(Some(b.is_true()));
                        *self = Self::OptBools(v);
                    }
                    return Ok(());
                }
                if let Ok(i) = obj.cast::<PyInt>() {
                    if let Ok(val) = i.extract::<i64>() {
                        if n == 0 {
                            let mut v = Vec::with_capacity(cap_hint);
                            v.push(val);
                            *self = Self::Ints(v);
                        } else {
                            let mut v = Vec::with_capacity(cap_hint.max(n + 1));
                            v.resize(n, None);
                            v.push(Some(val));
                            *self = Self::OptInts(v);
                        }
                        return Ok(());
                    }
                    let val = i.extract::<f64>()?;
                    if n == 0 {
                        let mut v = Vec::with_capacity(cap_hint);
                        v.push(val);
                        *self = Self::Floats(v);
                    } else {
                        let mut v = Vec::with_capacity(cap_hint.max(n + 1));
                        v.resize(n, None);
                        v.push(Some(val));
                        *self = Self::OptFloats(v);
                    }
                    return Ok(());
                }
                if let Ok(f) = obj.cast::<PyFloat>() {
                    if n == 0 {
                        let mut v = Vec::with_capacity(cap_hint);
                        v.push(f.value());
                        *self = Self::Floats(v);
                    } else {
                        let mut v = Vec::with_capacity(cap_hint.max(n + 1));
                        v.resize(n, None);
                        v.push(Some(f.value()));
                        *self = Self::OptFloats(v);
                    }
                    return Ok(());
                }
                if let Ok(s) = obj.cast::<PyString>() {
                    let mut a = StringArena::with_capacity(cap_hint.max(n + 1), 16);
                    for _ in 0..n {
                        a.push_none();
                    }
                    a.push(s.to_str()?);
                    *self = Self::Strings(a);
                    return Ok(());
                }
                if native_dates {
                    if let Some(dv) = try_extract_py_date_serial(obj)? {
                        match dv {
                            PyDateVal::Date(s) => {
                                let mut v = Vec::with_capacity(cap_hint.max(n + 1));
                                v.resize(n, None);
                                v.push(Some(s));
                                *self = Self::Dates(v);
                            }
                            PyDateVal::DateTime(s) => {
                                let mut v = Vec::with_capacity(cap_hint.max(n + 1));
                                v.resize(n, None);
                                v.push(Some(s));
                                *self = Self::DateTimes(v);
                            }
                        }
                        return Ok(());
                    }
                } else {
                    let mut iso = String::with_capacity(26);
                    if try_format_py_date(obj, &mut iso)? {
                        let mut a = StringArena::with_capacity(cap_hint.max(n + 1), 20);
                        for _ in 0..n {
                            a.push_none();
                        }
                        a.push(&iso);
                        *self = Self::Strings(a);
                        return Ok(());
                    }
                }
                Err(PyTypeError::new_err(format!(
                    "Unsupported cell value type: {}",
                    obj.get_type().name()?
                )))
            }
        }
    }

    fn promote_to_mixed(&mut self, cap_hint: usize) {
        let mut mixed = Vec::with_capacity(cap_hint);
        match self {
            Self::Empty(n) => mixed.resize(*n, CellValue::Empty),
            Self::Ints(v) => mixed.extend(v.iter().map(|&x| CellValue::Int(x))),
            Self::OptInts(v) => mixed.extend(
                v.iter()
                    .map(|opt| opt.map_or(CellValue::Empty, CellValue::Int)),
            ),
            Self::Floats(v) => mixed.extend(v.iter().map(|&x| CellValue::Float(x))),
            Self::OptFloats(v) => mixed.extend(
                v.iter()
                    .map(|opt| opt.map_or(CellValue::Empty, CellValue::Float)),
            ),
            Self::Bools(v) => mixed.extend(v.iter().map(|&x| CellValue::Bool(x))),
            Self::OptBools(v) => mixed.extend(
                v.iter()
                    .map(|opt| opt.map_or(CellValue::Empty, CellValue::Bool)),
            ),
            Self::Dates(v) => mixed.extend(
                v.iter()
                    .map(|opt| opt.map_or(CellValue::Empty, CellValue::Date)),
            ),
            Self::DateTimes(v) => mixed.extend(
                v.iter()
                    .map(|opt| opt.map_or(CellValue::Empty, CellValue::DateTime)),
            ),
            Self::Strings(a) => {
                for i in 0..a.len() {
                    mixed.push(match a.get(i) {
                        Some(s) => CellValue::Str(s.to_owned()),
                        None => CellValue::Empty,
                    });
                }
            }
            Self::Mixed(_) => return,
        }
        *self = Self::Mixed(mixed);
    }

    fn finish(self) -> ColumnData {
        match self {
            Self::Empty(n) => ColumnData::OptBools(vec![None; n]),
            Self::Ints(v) => ColumnData::Ints(v),
            Self::OptInts(v) => ColumnData::OptInts(v),
            Self::Floats(v) => ColumnData::Floats(v),
            Self::OptFloats(v) => ColumnData::OptFloats(v),
            Self::Bools(v) => ColumnData::Bools(v),
            Self::OptBools(v) => ColumnData::OptBools(v),
            Self::Dates(v) => ColumnData::Dates(v),
            Self::DateTimes(v) => ColumnData::DateTimes(v),
            Self::Strings(a) => ColumnData::Strings(a),
            Self::Mixed(v) => ColumnData::Mixed(v),
        }
    }
}

fn extract_from_iter<'py, I, T>(iter: I, cap_hint: usize, native_dates: bool) -> PyResult<ColumnData>
where
    I: Iterator<Item = T>,
    T: ItemResult<'py>,
{
    let mut builder = Builder::Empty(0);
    for item in iter {
        let obj = item.into_bound()?;
        builder.push(&obj, cap_hint, native_dates)?;
    }
    Ok(builder.finish())
}

/// Stream Python rows directly into `StreamingSheetState` with zero per-cell heap allocation.
fn stream_py_rows(
    state: &mut StreamingSheetState,
    mut sst: Option<&mut SstBuilder>,
    rows_obj: &Bound<'_, PyAny>,
    native_dates: bool,
) -> PyResult<()> {
    let mut row_int_buf = itoa::Buffer::new();
    let mut cell_int_buf = itoa::Buffer::new();
    let mut flt_buf = zmij::Buffer::new();
    let mut iso_buf = String::with_capacity(26);
    let nan_policy = state.nan_policy();

    let mut write_one_row = |row_obj: &Bound<'_, PyAny>| -> PyResult<()> {
        let excel_row = state.begin_row()?;
        let row_str = row_int_buf.format(excel_row).as_bytes();

        if let Ok(list) = row_obj.cast::<PyList>() {
            state.ensure_cols(list.len())?;
            for (col_idx, cell) in list.iter().enumerate() {
                write_py_cell(
                    state,
                    col_idx,
                    row_str,
                    &cell,
                    nan_policy,
                    native_dates,
                    sst.as_deref_mut(),
                    &mut cell_int_buf,
                    &mut flt_buf,
                    &mut iso_buf,
                )?;
            }
        } else if let Ok(tup) = row_obj.cast::<PyTuple>() {
            state.ensure_cols(tup.len())?;
            for (col_idx, cell) in tup.iter().enumerate() {
                write_py_cell(
                    state,
                    col_idx,
                    row_str,
                    &cell,
                    nan_policy,
                    native_dates,
                    sst.as_deref_mut(),
                    &mut cell_int_buf,
                    &mut flt_buf,
                    &mut iso_buf,
                )?;
            }
        } else {
            for (col_idx, cell_res) in row_obj.try_iter()?.enumerate() {
                let cell = cell_res?;
                state.ensure_cols(col_idx + 1)?;
                write_py_cell(
                    state,
                    col_idx,
                    row_str,
                    &cell,
                    nan_policy,
                    native_dates,
                    sst.as_deref_mut(),
                    &mut cell_int_buf,
                    &mut flt_buf,
                    &mut iso_buf,
                )?;
            }
        }
        state.end_row()?;
        Ok(())
    };

    if let Ok(list) = rows_obj.cast::<PyList>() {
        for row_obj in list.iter() {
            write_one_row(&row_obj)?;
        }
    } else if let Ok(tup) = rows_obj.cast::<PyTuple>() {
        for row_obj in tup.iter() {
            write_one_row(&row_obj)?;
        }
    } else {
        for row_res in rows_obj.try_iter()? {
            let row_obj = row_res?;
            write_one_row(&row_obj)?;
        }
    }
    Ok(())
}

#[allow(clippy::too_many_arguments)]
#[inline]
fn write_py_cell(
    state: &mut StreamingSheetState,
    col_idx: usize,
    row_str: &[u8],
    cell: &Bound<'_, PyAny>,
    nan_policy: NanPolicy,
    native_dates: bool,
    sst: Option<&mut SstBuilder>,
    cell_int_buf: &mut itoa::Buffer,
    flt_buf: &mut zmij::Buffer,
    iso_buf: &mut String,
) -> PyResult<()> {
    if cell.is_none() {
        return Ok(());
    }
    let col_ref: [u8; 4];
    let col_len: usize;
    {
        let src = state.col_letter(col_idx);
        col_len = src.len();
        let mut tmp = [0u8; 4];
        tmp[..col_len].copy_from_slice(src);
        col_ref = tmp;
    }
    let col_slice = &col_ref[..col_len];
    let buf = state.buf_mut();

    if let Ok(b) = cell.cast::<PyBool>() {
        write_cell_bool(buf, col_slice, row_str, b.is_true());
        return Ok(());
    }
    if let Ok(i) = cell.cast::<PyInt>() {
        match i.extract::<i64>() {
            Ok(v) => write_cell_int(buf, col_slice, row_str, v, cell_int_buf),
            Err(_) => {
                let v = i.extract::<f64>()?;
                write_cell_float(buf, col_slice, row_str, v, flt_buf, nan_policy)?;
            }
        }
        return Ok(());
    }
    if let Ok(f) = cell.cast::<PyFloat>() {
        write_cell_float(buf, col_slice, row_str, f.value(), flt_buf, nan_policy)?;
        return Ok(());
    }
    if let Ok(s) = cell.cast::<PyString>() {
        write_cell_str(buf, col_slice, row_str, s.to_str()?, sst, cell_int_buf);
        return Ok(());
    }
    if native_dates {
        if let Some(dv) = try_extract_py_date_serial(cell)? {
            match dv {
                PyDateVal::Date(ser) => {
                    write_cell_date_serial(buf, col_slice, row_str, ser, cell_int_buf);
                }
                PyDateVal::DateTime(ser) => {
                    write_cell_datetime_serial(buf, col_slice, row_str, ser, flt_buf);
                }
            }
            return Ok(());
        }
    } else {
        iso_buf.clear();
        if try_format_py_date(cell, iso_buf)? {
            write_cell_str(buf, col_slice, row_str, iso_buf, sst, cell_int_buf);
            return Ok(());
        }
    }
    Err(PyTypeError::new_err(format!(
        "Unsupported cell value type: {}",
        cell.get_type().name()?
    )))
}

fn parse_col_widths(obj: Option<&Bound<'_, PyAny>>) -> PyResult<Vec<(usize, f64)>> {
    let Some(obj) = obj else {
        return Ok(Vec::new());
    };
    let mut widths = Vec::new();
    if let Ok(dict) = obj.cast::<PyDict>() {
        for (k, v) in dict.iter() {
            let col_idx: usize = k.extract()?;
            if !v.is_none() {
                let w: f64 = v.extract()?;
                widths.push((col_idx, w));
            }
        }
        widths.sort_unstable_by_key(|&(c, _)| c);
        return Ok(widths);
    }
    for (col_idx, item_res) in obj.try_iter()?.enumerate() {
        let item = item_res?;
        if !item.is_none() {
            let w: f64 = item.extract()?;
            widths.push((col_idx, w));
        }
    }
    Ok(widths)
}

#[pyclass(name = "Writer")]
pub struct PyWriter {
    inner: Arc<Mutex<WorkbookWriter>>,
    default_path: Option<PathBuf>,
}

#[pyclass(name = "SheetWriter")]
pub struct PySheetWriter {
    workbook: Arc<Mutex<WorkbookWriter>>,
    sheet_idx: usize,
}

#[pymethods]
impl PyWriter {
    #[new]
    #[pyo3(signature = (path=None, *, compression_level=1, shared_strings=false, native_dates=false, nan_policy="empty"))]
    fn new(
        path: Option<PathBuf>,
        compression_level: u32,
        shared_strings: bool,
        native_dates: bool,
        nan_policy: &str,
    ) -> PyResult<Self> {
        let policy = parse_nan_policy(nan_policy)?;
        let wb = WorkbookWriter::with_options(compression_level, shared_strings, native_dates, policy)?;
        Ok(Self {
            inner: Arc::new(Mutex::new(wb)),
            default_path: path,
        })
    }

    #[pyo3(signature = (name, headers=None, *, freeze_panes=None, auto_filter=false, col_widths=None, hidden=false, tab_color=None))]
    #[allow(clippy::too_many_arguments)]
    fn add_sheet(
        &self,
        name: &str,
        headers: Option<Vec<String>>,
        freeze_panes: Option<(usize, usize)>,
        auto_filter: bool,
        col_widths: Option<&Bound<'_, PyAny>>,
        hidden: bool,
        tab_color: Option<&str>,
    ) -> PyResult<PySheetWriter> {
        let widths = parse_col_widths(col_widths)?;
        let norm_color = tab_color.map(normalize_tab_color).transpose()?;
        let opts = SheetOptions {
            freeze_panes,
            auto_filter,
            col_widths: widths,
            hidden,
            tab_color: norm_color,
        };
        let mut wb = self.inner.lock().map_err(|_| TurboError::value("Lock poisoned"))?;
        let sheet_idx = wb.add_sheet_with_options(name, headers.unwrap_or_default(), opts)?;
        Ok(PySheetWriter {
            workbook: Arc::clone(&self.inner),
            sheet_idx,
        })
    }

    #[pyo3(signature = (path=None))]
    fn save(&self, py: Python<'_>, path: Option<PathBuf>) -> PyResult<()> {
        let target = path
            .or_else(|| self.default_path.clone())
            .ok_or_else(|| PyValueError::new_err("No output path specified for save()"))?;
        let inner = Arc::clone(&self.inner);
        py.detach(move || {
            let mut wb = inner.lock().map_err(|_| TurboError::value("Lock poisoned"))?;
            wb.save_to_file(&target)
        })?;
        Ok(())
    }

    fn to_bytes<'py>(&self, py: Python<'py>) -> PyResult<Bound<'py, PyBytes>> {
        let inner = Arc::clone(&self.inner);
        let data = py.detach(move || {
            let mut wb = inner.lock().map_err(|_| TurboError::value("Lock poisoned"))?;
            wb.save_to_bytes()
        })?;
        Ok(PyBytes::new(py, &data))
    }

    fn __enter__(slf: PyRef<'_, Self>) -> PyRef<'_, Self> {
        slf
    }

    fn __exit__(
        &self,
        py: Python<'_>,
        exc_type: Option<&Bound<'_, PyAny>>,
        _exc_val: Option<&Bound<'_, PyAny>>,
        _exc_tb: Option<&Bound<'_, PyAny>>,
    ) -> PyResult<bool> {
        if exc_type.is_none() {
            let should_save = {
                let wb = self.inner.lock().map_err(|_| TurboError::value("Lock poisoned"))?;
                !wb.finished && self.default_path.is_some()
            };
            if should_save {
                self.save(py, None)?;
            }
        }
        Ok(false)
    }
}

#[pymethods]
impl PySheetWriter {
    #[pyo3(signature = (data, name=None))]
    fn add_column(
        &self,
        py: Python<'_>,
        data: &Bound<'_, PyAny>,
        name: Option<String>,
    ) -> PyResult<()> {
        let native_dates = self
            .workbook
            .lock()
            .map_err(|_| TurboError::value("Lock poisoned"))?
            .native_dates;
        let col = extract_column(py, data, native_dates)?;
        let mut wb = self
            .workbook
            .lock()
            .map_err(|_| TurboError::value("Lock poisoned"))?;
        wb.add_column(self.sheet_idx, col, name)?;
        Ok(())
    }

    fn write_columns(&self, py: Python<'_>, columns: &Bound<'_, PyAny>) -> PyResult<()> {
        let native_dates = self
            .workbook
            .lock()
            .map_err(|_| TurboError::value("Lock poisoned"))?
            .native_dates;

        // Zero-copy Arrow C Stream fast path (Polars DataFrame, PyArrow Table/RecordBatch, DuckDB, etc.)
        if columns.hasattr("__arrow_c_stream__")? {
            let cap_any = columns.call_method0("__arrow_c_stream__")?;
            let capsule = cap_any.cast::<PyCapsule>()?;
            let cols = extract_columns_from_arrow_stream(capsule, native_dates)?;
            let mut wb = self
                .workbook
                .lock()
                .map_err(|_| TurboError::value("Lock poisoned"))?;
            for (header, col) in cols {
                wb.add_column(self.sheet_idx, col, Some(header))?;
            }
            return Ok(());
        }

        if let Ok(dict) = columns.cast::<PyDict>() {
            for (k, v) in dict.iter() {
                let header: String = k.extract()?;
                let col = extract_column(py, &v, native_dates)?;
                let mut wb = self
                    .workbook
                    .lock()
                    .map_err(|_| TurboError::value("Lock poisoned"))?;
                wb.add_column(self.sheet_idx, col, Some(header))?;
            }
            return Ok(());
        }
        for item_res in columns.try_iter()? {
            let item = item_res?;
            let col = extract_column(py, &item, native_dates)?;
            let mut wb = self
                .workbook
                .lock()
                .map_err(|_| TurboError::value("Lock poisoned"))?;
            wb.add_column(self.sheet_idx, col, None)?;
        }
        Ok(())
    }

    fn write_rows(&self, py: Python<'_>, rows: &Bound<'_, PyAny>) -> PyResult<()> {
        // Zero-copy 2D C-contiguous NumPy/buffer matrix fast path (runs off-GIL!)
        if let Some(matrix) = try_extract_2d_buffer(py, rows)? {
            let workbook = Arc::clone(&self.workbook);
            let sheet_idx = self.sheet_idx;
            py.detach(move || {
                let mut wb = workbook
                    .lock()
                    .map_err(|_| TurboError::value("Lock poisoned"))?;
                wb.check_open()?;
                let level = wb.compression_level;
                let nan_policy = wb.nan_policy;
                let WorkbookWriter {
                    ref mut sheets,
                    ref mut sst,
                    ..
                } = *wb;
                let len = sheets.len();
                let sheet = sheets.get_mut(sheet_idx).ok_or_else(|| {
                    TurboError::index(format!("Sheet index {sheet_idx} out of range (0..{len})"))
                })?;
                let state = sheet.ensure_streaming(level, nan_policy, sst.as_mut())?;
                stream_2d_matrix(state, matrix)
            })?;
            return Ok(());
        }

        let mut wb = self
            .workbook
            .lock()
            .map_err(|_| TurboError::value("Lock poisoned"))?;
        wb.check_open()?;
        let level = wb.compression_level;
        let nan_policy = wb.nan_policy;
        let native_dates = wb.native_dates;
        let WorkbookWriter {
            ref mut sheets,
            ref mut sst,
            ..
        } = *wb;
        let len = sheets.len();
        let sheet = sheets
            .get_mut(self.sheet_idx)
            .ok_or_else(|| TurboError::index(format!("Sheet index {} out of range (0..{len})", self.sheet_idx)))?;
        let state = sheet.ensure_streaming(level, nan_policy, sst.as_mut())?;
        stream_py_rows(state, sst.as_mut(), rows, native_dates)
    }
}

enum Matrix2D {
    Floats { data: Vec<f64>, nrows: usize, ncols: usize },
    Ints { data: Vec<i64>, nrows: usize, ncols: usize },
    Bools { data: Vec<bool>, nrows: usize, ncols: usize },
}

fn try_extract_2d_buffer(py: Python<'_>, obj: &Bound<'_, PyAny>) -> PyResult<Option<Matrix2D>> {
    if obj.is_instance_of::<PyList>()
        || obj.is_instance_of::<PyTuple>()
        || obj.is_instance_of::<PyString>()
        || obj.is_instance_of::<PyBytes>()
        || obj.is_instance_of::<PyByteArray>()
    {
        return Ok(None);
    }
    let Ok(buf) = PyUntypedBuffer::get(obj) else {
        return Ok(None);
    };
    if buf.dimensions() != 2 || !buf.is_c_contiguous() {
        return Ok(None);
    }
    let shape = buf.shape();
    let (nrows, ncols) = (shape[0], shape[1]);
    let mat = match ElementType::from_format(buf.format()) {
        ElementType::Float { bytes: 8 } => Matrix2D::Floats {
            data: buf.into_typed::<f64>()?.to_vec(py)?,
            nrows,
            ncols,
        },
        ElementType::Float { bytes: 4 } => Matrix2D::Floats {
            data: buf
                .into_typed::<f32>()?
                .to_vec(py)?
                .into_iter()
                .map(f64::from)
                .collect(),
            nrows,
            ncols,
        },
        ElementType::SignedInteger { bytes: 8 } => Matrix2D::Ints {
            data: buf.into_typed::<i64>()?.to_vec(py)?,
            nrows,
            ncols,
        },
        ElementType::SignedInteger { bytes: 4 } => Matrix2D::Ints {
            data: buf
                .into_typed::<i32>()?
                .to_vec(py)?
                .into_iter()
                .map(i64::from)
                .collect(),
            nrows,
            ncols,
        },
        ElementType::SignedInteger { bytes: 2 } => Matrix2D::Ints {
            data: buf
                .into_typed::<i16>()?
                .to_vec(py)?
                .into_iter()
                .map(i64::from)
                .collect(),
            nrows,
            ncols,
        },
        ElementType::SignedInteger { bytes: 1 } => Matrix2D::Ints {
            data: buf
                .into_typed::<i8>()?
                .to_vec(py)?
                .into_iter()
                .map(i64::from)
                .collect(),
            nrows,
            ncols,
        },
        ElementType::UnsignedInteger { bytes: 4 } => Matrix2D::Ints {
            data: buf
                .into_typed::<u32>()?
                .to_vec(py)?
                .into_iter()
                .map(i64::from)
                .collect(),
            nrows,
            ncols,
        },
        ElementType::UnsignedInteger { bytes: 2 } => Matrix2D::Ints {
            data: buf
                .into_typed::<u16>()?
                .to_vec(py)?
                .into_iter()
                .map(i64::from)
                .collect(),
            nrows,
            ncols,
        },
        ElementType::UnsignedInteger { bytes: 1 } => Matrix2D::Ints {
            data: buf
                .into_typed::<u8>()?
                .to_vec(py)?
                .into_iter()
                .map(i64::from)
                .collect(),
            nrows,
            ncols,
        },
        ElementType::Bool => {
            let len = buf.item_count();
            let raw = if len == 0 {
                &[][..]
            } else {
                unsafe { std::slice::from_raw_parts(buf.buf_ptr() as *const u8, len) }
            };
            Matrix2D::Bools {
                data: raw.iter().map(|&b| b != 0).collect(),
                nrows,
                ncols,
            }
        }
        _ => return Ok(None),
    };
    Ok(Some(mat))
}

fn stream_2d_matrix(state: &mut StreamingSheetState, mat: Matrix2D) -> crate::error::Result<()> {
    let mut row_int_buf = itoa::Buffer::new();
    let mut cell_int_buf = itoa::Buffer::new();
    let mut flt_buf = zmij::Buffer::new();
    let nan_policy = state.nan_policy();

    match mat {
        Matrix2D::Floats { data, nrows, ncols } => {
            state.ensure_cols(ncols)?;
            let col_letters: Vec<Box<[u8]>> =
                (0..ncols).map(|c| state.col_letter(c).into()).collect();
            for r in 0..nrows {
                let excel_row = state.begin_row()?;
                let row_str = row_int_buf.format(excel_row).as_bytes();
                let row_slice = &data[r * ncols..(r + 1) * ncols];
                let buf = state.buf_mut();
                for (c, &val) in row_slice.iter().enumerate() {
                    write_cell_float(buf, &col_letters[c], row_str, val, &mut flt_buf, nan_policy)?;
                }
                state.end_row()?;
            }
        }
        Matrix2D::Ints { data, nrows, ncols } => {
            state.ensure_cols(ncols)?;
            let col_letters: Vec<Box<[u8]>> =
                (0..ncols).map(|c| state.col_letter(c).into()).collect();
            for r in 0..nrows {
                let excel_row = state.begin_row()?;
                let row_str = row_int_buf.format(excel_row).as_bytes();
                let row_slice = &data[r * ncols..(r + 1) * ncols];
                let buf = state.buf_mut();
                for (c, &val) in row_slice.iter().enumerate() {
                    write_cell_int(buf, &col_letters[c], row_str, val, &mut cell_int_buf);
                }
                state.end_row()?;
            }
        }
        Matrix2D::Bools { data, nrows, ncols } => {
            state.ensure_cols(ncols)?;
            let col_letters: Vec<Box<[u8]>> =
                (0..ncols).map(|c| state.col_letter(c).into()).collect();
            for r in 0..nrows {
                let excel_row = state.begin_row()?;
                let row_str = row_int_buf.format(excel_row).as_bytes();
                let row_slice = &data[r * ncols..(r + 1) * ncols];
                let buf = state.buf_mut();
                for (c, &val) in row_slice.iter().enumerate() {
                    write_cell_bool(buf, &col_letters[c], row_str, val);
                }
                state.end_row()?;
            }
        }
    }
    Ok(())
}
