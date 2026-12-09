use crate::arrow_ffi::{rows_to_arrow_table, PyArrowTable};
use crate::error::TurboError;
use crate::reader::sheet::{ParsedCell, ParsedRow, ReadOptions, SheetScanner};
use crate::reader::sst::SharedStrings;
use crate::reader::WorkbookReader;
use crate::util::date::ExcelDateTime;
use pyo3::buffer::PyUntypedBuffer;
use pyo3::exceptions::{PyIndexError, PyTypeError, PyValueError};
use pyo3::prelude::*;
use pyo3::types::{
    PyBool, PyByteArray, PyBytes, PyDate, PyDateTime, PyDict, PyFloat, PyInt, PyList, PyString,
};
use std::path::PathBuf;
use std::sync::{Arc, Mutex};

type SharedWorkbook = Arc<Mutex<Option<Arc<WorkbookReader>>>>;
type SstPyCache = Arc<Mutex<Vec<Option<Py<PyString>>>>>;

fn get_open_wb(slot: &SharedWorkbook) -> PyResult<Arc<WorkbookReader>> {
    slot.lock()
        .map_err(|_| TurboError::value("Reader lock poisoned"))?
        .as_ref()
        .map(Arc::clone)
        .ok_or_else(|| PyValueError::new_err("Reader is closed"))
}

#[inline]
fn cell_to_py<'py>(
    py: Python<'py>,
    cell: &ParsedCell,
    sst: &SharedStrings,
    sst_cache: &mut Vec<Option<Py<PyString>>>,
) -> PyResult<Py<PyAny>> {
    match cell {
        ParsedCell::Empty => Ok(py.None()),
        ParsedCell::Int(v) => Ok(PyInt::new(py, *v).unbind().into_any()),
        ParsedCell::Float(v) => Ok(PyFloat::new(py, *v).unbind().into_any()),
        ParsedCell::Bool(v) => Ok(PyBool::new(py, *v).to_owned().unbind().into_any()),
        ParsedCell::Str(s) => Ok(PyString::new(py, s).unbind().into_any()),
        ParsedCell::Sst(idx) => {
            let i = *idx as usize;
            if i < sst_cache.len() {
                if let Some(cached) = &sst_cache[i] {
                    return Ok(cached.clone_ref(py).into_any());
                }
            } else if i < sst.len() {
                sst_cache.resize_with(sst.len(), || None);
            }
            match sst.get(i) {
                Some(s) => {
                    let py_str = PyString::new(py, s).unbind();
                    let out = py_str.clone_ref(py).into_any();
                    if i < sst_cache.len() {
                        sst_cache[i] = Some(py_str);
                    }
                    Ok(out)
                }
                None => Ok(py.None()),
            }
        }
        ParsedCell::Date(dt) => match *dt {
            ExcelDateTime::Date { year, month, day } => {
                Ok(PyDate::new(py, year, month, day)?.unbind().into_any())
            }
            ExcelDateTime::DateTime {
                year,
                month,
                day,
                hour,
                minute,
                second,
                microsecond,
            } => Ok(
                PyDateTime::new(py, year, month, day, hour, minute, second, microsecond, None)?
                    .unbind()
                    .into_any(),
            ),
        },
    }
}

fn rows_to_py_list<'py>(
    py: Python<'py>,
    rows: &[ParsedRow],
    sst: &SharedStrings,
    sst_cache_lock: &SstPyCache,
) -> PyResult<Bound<'py, PyList>> {
    let mut cache = sst_cache_lock
        .lock()
        .map_err(|_| TurboError::value("SST cache lock poisoned"))?;
    let mut py_rows: Vec<Bound<'py, PyList>> = Vec::with_capacity(rows.len());
    let mut row_objs: Vec<Py<PyAny>> = Vec::new();

    for row in rows {
        row_objs.clear();
        row_objs.reserve(row.cells.len());
        for cell in &row.cells {
            row_objs.push(cell_to_py(py, cell, sst, &mut cache)?);
        }
        py_rows.push(PyList::new(py, row_objs.drain(..))?);
    }
    PyList::new(py, py_rows)
}

fn rows_to_py_columns_dict<'py>(
    py: Python<'py>,
    rows: &[ParsedRow],
    width: usize,
    header: bool,
    sst: &SharedStrings,
    sst_cache_lock: &SstPyCache,
) -> PyResult<Bound<'py, PyDict>> {
    let dict = PyDict::new(py);
    if rows.is_empty() || width == 0 {
        return Ok(dict);
    }

    let mut cache = sst_cache_lock
        .lock()
        .map_err(|_| TurboError::value("SST cache lock poisoned"))?;

    let (col_names, data_rows): (Vec<String>, &[ParsedRow]) = if header {
        let mut names = Vec::with_capacity(width);
        for (c, cell) in rows[0].cells.iter().enumerate() {
            let raw = match cell {
                ParsedCell::Str(s) if !s.is_empty() => s.clone(),
                ParsedCell::Sst(si) => match sst.get(*si as usize) {
                    Some(s) if !s.is_empty() => s.to_owned(),
                    _ => format!("col_{c}"),
                },
                ParsedCell::Int(v) => v.to_string(),
                ParsedCell::Float(v) => v.to_string(),
                ParsedCell::Bool(b) => b.to_string(),
                ParsedCell::Date(dt) => {
                    let mut s = String::with_capacity(26);
                    dt.format_iso(&mut s);
                    s
                }
                _ => format!("col_{c}"),
            };
            names.push(raw);
        }
        (names, &rows[1..])
    } else {
        ((0..width).map(|c| format!("col_{c}")).collect(), rows)
    };

    let mut col_objs: Vec<Py<PyAny>> = Vec::with_capacity(data_rows.len());
    for (c, col_name) in col_names.iter().enumerate() {
        col_objs.clear();
        for row in data_rows {
            let cell = row.cells.get(c).unwrap_or(&ParsedCell::Empty);
            col_objs.push(cell_to_py(py, cell, sst, &mut cache)?);
        }
        dict.set_item(col_name, PyList::new(py, col_objs.drain(..))?)?;
    }
    Ok(dict)
}

fn open_reader_from_py(py: Python<'_>, source: &Bound<'_, PyAny>) -> PyResult<WorkbookReader> {
    if let Ok(b) = source.cast::<PyBytes>() {
        let owned = b.as_bytes().to_vec();
        return Ok(py.detach(move || WorkbookReader::open_bytes(owned))?);
    }
    if let Ok(b) = source.cast::<PyByteArray>() {
        // SAFETY: Copy bytes while holding the GIL before releasing GIL for parsing.
        let owned = unsafe { b.as_bytes().to_vec() };
        return Ok(py.detach(move || WorkbookReader::open_bytes(owned))?);
    }
    if !source.is_instance_of::<PyString>() {
        if let Ok(buf) = PyUntypedBuffer::get(source) {
            let typed = buf.into_typed::<u8>()?;
            let owned = typed.to_vec(py)?;
            return Ok(py.detach(move || WorkbookReader::open_bytes(owned))?);
        }
    }
    let path: PathBuf = source.extract().map_err(|_| {
        PyTypeError::new_err("source must be a path (str/PathLike) or bytes-like object")
    })?;
    Ok(py.detach(move || WorkbookReader::open_path(&path))?)
}

fn resolve_sheet_key(wb: &WorkbookReader, key: &Bound<'_, PyAny>) -> PyResult<usize> {
    if let Ok(name) = key.cast::<PyString>() {
        return Ok(wb.resolve_sheet_index_by_name(name.to_str()?)?);
    }
    if let Ok(idx_i64) = key.extract::<isize>() {
        let len = wb.sheet_count() as isize;
        let norm = if idx_i64 < 0 { len + idx_i64 } else { idx_i64 };
        if norm < 0 || norm >= len {
            return Err(PyIndexError::new_err(format!(
                "Sheet index {idx_i64} out of range (0..{len})"
            )));
        }
        return Ok(norm as usize);
    }
    Err(PyTypeError::new_err(
        "Sheet selector must be an int index or str name",
    ))
}

enum ColSelector {
    Index(usize),
    Name(String),
}

fn parse_col_selectors(cols_obj: Option<&Bound<'_, PyAny>>) -> PyResult<Option<Vec<ColSelector>>> {
    let Some(obj) = cols_obj else {
        return Ok(None);
    };
    let mut out = Vec::new();
    for item_res in obj.try_iter()? {
        let item = item_res?;
        if let Ok(s) = item.cast::<PyString>() {
            out.push(ColSelector::Name(s.to_str()?.to_owned()));
        } else if let Ok(i) = item.extract::<usize>() {
            out.push(ColSelector::Index(i));
        } else {
            return Err(PyTypeError::new_err(
                "columns elements must be non-negative int indices or str header names",
            ));
        }
    }
    Ok(Some(out))
}

fn resolve_col_selectors(
    wb: &WorkbookReader,
    sheet_idx: usize,
    header_row: usize,
    selectors: Option<Vec<ColSelector>>,
) -> Result<Option<Vec<usize>>, TurboError> {
    let Some(sels) = selectors else {
        return Ok(None);
    };
    let has_names = sels.iter().any(|s| matches!(s, ColSelector::Name(_)));
    if !has_names {
        return Ok(Some(
            sels.into_iter()
                .map(|s| match s {
                    ColSelector::Index(i) => i,
                    ColSelector::Name(_) => unreachable!(),
                })
                .collect(),
        ));
    }
    let headers = wb.read_header_strings(sheet_idx, header_row)?;
    let mut indices = Vec::with_capacity(sels.len());
    for sel in sels {
        match sel {
            ColSelector::Index(i) => indices.push(i),
            ColSelector::Name(name) => {
                let idx = headers
                    .iter()
                    .position(|h| h == &name)
                    .ok_or_else(|| TurboError::value(format!("Column '{name}' not found in header row")))?;
                indices.push(idx);
            }
        }
    }
    Ok(Some(indices))
}

#[pyclass(name = "Reader")]
pub struct PyReader {
    wb: SharedWorkbook,
    sst_cache: SstPyCache,
}

#[pymethods]
impl PyReader {
    #[new]
    fn new(py: Python<'_>, source: &Bound<'_, PyAny>) -> PyResult<Self> {
        let wb = open_reader_from_py(py, source)?;
        Ok(Self {
            wb: Arc::new(Mutex::new(Some(Arc::new(wb)))),
            sst_cache: Arc::new(Mutex::new(Vec::new())),
        })
    }

    #[getter]
    fn sheet_names(&self) -> PyResult<Vec<String>> {
        let wb = get_open_wb(&self.wb)?;
        Ok(wb.sheet_names().into_iter().map(str::to_owned).collect())
    }

    #[getter]
    fn sheet_states<'py>(&self, py: Python<'py>) -> PyResult<Bound<'py, PyDict>> {
        let wb = get_open_wb(&self.wb)?;
        let dict = PyDict::new(py);
        for (name, state) in wb.sheet_states() {
            dict.set_item(name, state)?;
        }
        Ok(dict)
    }

    #[getter]
    fn defined_names<'py>(&self, py: Python<'py>) -> PyResult<Bound<'py, PyDict>> {
        let wb = get_open_wb(&self.wb)?;
        let dict = PyDict::new(py);
        for (name, formula) in wb.defined_names() {
            dict.set_item(name, formula)?;
        }
        Ok(dict)
    }

    fn __len__(&self) -> PyResult<usize> {
        Ok(get_open_wb(&self.wb)?.sheet_count())
    }

    fn __getitem__(&self, key: &Bound<'_, PyAny>) -> PyResult<PySheetReader> {
        self.sheet(key)
    }

    fn sheet(&self, key: &Bound<'_, PyAny>) -> PyResult<PySheetReader> {
        let wb = get_open_wb(&self.wb)?;
        let idx = resolve_sheet_key(&wb, key)?;
        Ok(PySheetReader {
            wb: Arc::clone(&self.wb),
            sheet_idx: idx,
            sst_cache: Arc::clone(&self.sst_cache),
        })
    }

    /// Read all (or selected) sheets in parallel across CPU cores via `rayon`.
    #[pyo3(signature = (*, sheets=None, header=true, as_columns=false, start_row=0, end_row=None, skip_empty=false, dates=true, fill_merged=false))]
    #[allow(clippy::too_many_arguments)]
    fn read_all<'py>(
        &self,
        py: Python<'py>,
        sheets: Option<&Bound<'_, PyAny>>,
        header: bool,
        as_columns: bool,
        start_row: usize,
        end_row: Option<usize>,
        skip_empty: bool,
        dates: bool,
        fill_merged: bool,
    ) -> PyResult<Bound<'py, PyDict>> {
        let wb = get_open_wb(&self.wb)?;
        let indices: Vec<usize> = match sheets {
            Some(sel) => {
                let mut out = Vec::new();
                for item in sel.try_iter()? {
                    out.push(resolve_sheet_key(&wb, &item?)?);
                }
                out
            }
            None => (0..wb.sheet_count()).collect(),
        };
        let opts = ReadOptions {
            start_row,
            end_row,
            columns: None,
            skip_empty,
            dates,
            fill_merged,
        };
        let wb_bg = Arc::clone(&wb);
        let parsed = py.detach(move || wb_bg.read_sheets_parallel(&indices, &opts))?;
        let sst = wb.sst();
        let out = PyDict::new(py);
        for (name, rows, width) in parsed {
            if as_columns {
                let col_dict = rows_to_py_columns_dict(py, &rows, width, header, sst, &self.sst_cache)?;
                out.set_item(name, col_dict)?;
            } else {
                let py_rows = rows_to_py_list(py, &rows, sst, &self.sst_cache)?;
                out.set_item(name, py_rows)?;
            }
        }
        Ok(out)
    }

    /// Release the underlying workbook archive and mmap file handle immediately.
    /// Important on Windows where live memory-mapped files cannot be deleted or overwritten.
    fn close(&self) -> PyResult<()> {
        let mut guard = self
            .wb
            .lock()
            .map_err(|_| TurboError::value("Reader lock poisoned"))?;
        *guard = None;
        drop(guard);
        let mut cache = self
            .sst_cache
            .lock()
            .map_err(|_| TurboError::value("SST cache lock poisoned"))?;
        cache.clear();
        Ok(())
    }

    fn __enter__(slf: PyRef<'_, Self>) -> PyRef<'_, Self> {
        slf
    }

    fn __exit__(
        &self,
        _exc_type: Option<&Bound<'_, PyAny>>,
        _exc_val: Option<&Bound<'_, PyAny>>,
        _exc_tb: Option<&Bound<'_, PyAny>>,
    ) -> PyResult<bool> {
        self.close()?;
        Ok(false)
    }
}

#[pyclass(name = "SheetReader")]
pub struct PySheetReader {
    wb: SharedWorkbook,
    sheet_idx: usize,
    sst_cache: SstPyCache,
}

#[pymethods]
impl PySheetReader {
    #[getter]
    fn name(&self) -> PyResult<String> {
        let wb = get_open_wb(&self.wb)?;
        Ok(wb.sheet_name(self.sheet_idx)?.to_owned())
    }

    /// Fast `(rows, cols)` estimate from `<dimension ref="..."/>` without scanning sheet data.
    #[getter]
    fn shape(&self, py: Python<'_>) -> PyResult<Option<(usize, usize)>> {
        let wb = get_open_wb(&self.wb)?;
        let idx = self.sheet_idx;
        Ok(py.detach(move || wb.sheet_dimension(idx))?)
    }

    /// Return 0-based inclusive `(start_row, start_col, end_row, end_col)` merged cell ranges.
    #[getter]
    fn merged_cells(&self, py: Python<'_>) -> PyResult<Vec<(usize, usize, usize, usize)>> {
        let wb = get_open_wb(&self.wb)?;
        let idx = self.sheet_idx;
        Ok(py.detach(move || wb.merged_cells(idx))?)
    }

    /// Instant read of the first row (row 0) via early-exit streaming.
    #[getter]
    fn headers<'py>(&self, py: Python<'py>) -> PyResult<Bound<'py, PyList>> {
        let wb = get_open_wb(&self.wb)?;
        let wb_bg = Arc::clone(&wb);
        let idx = self.sheet_idx;
        let row = py.detach(move || {
            let opts = ReadOptions {
                start_row: 0,
                end_row: Some(1),
                columns: None,
                skip_empty: false,
                dates: true,
                fill_merged: false,
            };
            let mut scanner = wb_bg.open_sheet_scanner(idx, opts)?;
            let row = scanner.next_row()?;
            if let Some(ref r) = row {
                if r.cells.iter().any(|c| matches!(c, ParsedCell::Sst(_))) {
                    let _ = wb_bg.sst();
                }
            }
            Ok::<_, TurboError>(row)
        })?;
        let Some(row) = row else {
            return Ok(PyList::empty(py));
        };
        let mut cache = self
            .sst_cache
            .lock()
            .map_err(|_| TurboError::value("SST cache lock poisoned"))?;
        let sst = wb.sst();
        let mut objs = Vec::with_capacity(row.cells.len());
        for cell in &row.cells {
            objs.push(cell_to_py(py, cell, sst, &mut cache)?);
        }
        PyList::new(py, objs)
    }

    #[pyo3(signature = (*, start_row=0, end_row=None, columns=None, skip_empty=false, dates=true, fill_merged=false))]
    #[allow(clippy::too_many_arguments)]
    fn read_rows<'py>(
        &self,
        py: Python<'py>,
        start_row: usize,
        end_row: Option<usize>,
        columns: Option<&Bound<'_, PyAny>>,
        skip_empty: bool,
        dates: bool,
        fill_merged: bool,
    ) -> PyResult<Bound<'py, PyList>> {
        let selectors = parse_col_selectors(columns)?;
        let wb = get_open_wb(&self.wb)?;
        let wb_bg = Arc::clone(&wb);
        let idx = self.sheet_idx;
        let rows = py.detach(move || {
            let resolved_cols = resolve_col_selectors(&wb_bg, idx, start_row, selectors)?;
            let opts = ReadOptions {
                start_row,
                end_row,
                columns: resolved_cols,
                skip_empty,
                dates,
                fill_merged,
            };
            let (rows, _) = wb_bg.read_all_rows(idx, opts)?;
            // Warm up SST while still off-GIL if any SST cell exists
            if rows.iter().any(|r| r.cells.iter().any(|c| matches!(c, ParsedCell::Sst(_)))) {
                let _ = wb_bg.sst();
            }
            Ok::<_, TurboError>(rows)
        })?;
        rows_to_py_list(py, &rows, wb.sst(), &self.sst_cache)
    }

    #[pyo3(signature = (*, header=true, start_row=0, end_row=None, columns=None, skip_empty=false, dates=true, fill_merged=false))]
    #[allow(clippy::too_many_arguments)]
    fn read_columns<'py>(
        &self,
        py: Python<'py>,
        header: bool,
        start_row: usize,
        end_row: Option<usize>,
        columns: Option<&Bound<'_, PyAny>>,
        skip_empty: bool,
        dates: bool,
        fill_merged: bool,
    ) -> PyResult<Bound<'py, PyDict>> {
        let selectors = parse_col_selectors(columns)?;
        let wb = get_open_wb(&self.wb)?;
        let wb_bg = Arc::clone(&wb);
        let idx = self.sheet_idx;
        let (rows, width) = py.detach(move || {
            let resolved_cols = resolve_col_selectors(&wb_bg, idx, start_row, selectors)?;
            let opts = ReadOptions {
                start_row,
                end_row,
                columns: resolved_cols,
                skip_empty,
                dates,
                fill_merged,
            };
            let res = wb_bg.read_all_rows(idx, opts)?;
            if res.0.iter().any(|r| r.cells.iter().any(|c| matches!(c, ParsedCell::Sst(_)))) {
                let _ = wb_bg.sst();
            }
            Ok::<_, TurboError>(res)
        })?;

        rows_to_py_columns_dict(py, &rows, width, header, wb.sst(), &self.sst_cache)
    }

    /// Zero-boxing columnar read returning an Arrow PyCapsule (`__arrow_c_stream__`) container.
    /// Consumable directly by `pyarrow.table(...)`, `polars.from_arrow(...)`, and DuckDB.
    #[pyo3(signature = (*, header=true, start_row=0, end_row=None, columns=None, skip_empty=false, dates=true, fill_merged=false))]
    #[allow(clippy::too_many_arguments)]
    fn read_arrow(
        &self,
        py: Python<'_>,
        header: bool,
        start_row: usize,
        end_row: Option<usize>,
        columns: Option<&Bound<'_, PyAny>>,
        skip_empty: bool,
        dates: bool,
        fill_merged: bool,
    ) -> PyResult<PyArrowTable> {
        let selectors = parse_col_selectors(columns)?;
        let wb = get_open_wb(&self.wb)?;
        let idx = self.sheet_idx;
        let table = py.detach(move || {
            let resolved_cols = resolve_col_selectors(&wb, idx, start_row, selectors)?;
            let opts = ReadOptions {
                start_row,
                end_row,
                columns: resolved_cols,
                skip_empty,
                dates,
                fill_merged,
            };
            let (rows, width) = wb.read_all_rows(idx, opts)?;
            let sst = wb.sst();
            Ok::<_, TurboError>(rows_to_arrow_table(&rows, width, header, sst))
        })?;
        Ok(PyArrowTable::from_data(table))
    }

    #[pyo3(signature = (*, batch_size=4096, start_row=0, end_row=None, columns=None, skip_empty=false, dates=true))]
    #[allow(clippy::too_many_arguments)]
    fn iter_rows(
        &self,
        py: Python<'_>,
        batch_size: usize,
        start_row: usize,
        end_row: Option<usize>,
        columns: Option<&Bound<'_, PyAny>>,
        skip_empty: bool,
        dates: bool,
    ) -> PyResult<PyRowBatchIterator> {
        if batch_size == 0 {
            return Err(PyValueError::new_err("batch_size must be > 0"));
        }
        let selectors = parse_col_selectors(columns)?;
        let wb = get_open_wb(&self.wb)?;
        let wb_bg = Arc::clone(&wb);
        let idx = self.sheet_idx;
        let (scanner, fixed_width) = py.detach(move || {
            let resolved_cols = resolve_col_selectors(&wb_bg, idx, start_row, selectors)?;
            let fixed_width = resolved_cols.as_ref().map(Vec::len);
            let opts = ReadOptions {
                start_row,
                end_row,
                columns: resolved_cols,
                skip_empty,
                dates,
                fill_merged: false,
            };
            let scanner = wb_bg.open_sheet_scanner(idx, opts)?;
            Ok::<_, TurboError>((scanner, fixed_width))
        })?;
        Ok(PyRowBatchIterator {
            sst_cache: Arc::clone(&self.sst_cache),
            state: Mutex::new(Some(BatchState {
                wb,
                scanner,
                expected_row: start_row,
                skip_empty,
                fixed_width,
                max_col_seen: 0,
                pending_row: None,
                finished: false,
            })),
            batch_size,
        })
    }
}

struct BatchState {
    wb: Arc<WorkbookReader>,
    scanner: SheetScanner,
    expected_row: usize,
    skip_empty: bool,
    fixed_width: Option<usize>,
    max_col_seen: usize,
    pending_row: Option<ParsedRow>,
    finished: bool,
}

#[pyclass(name = "RowBatchIterator")]
pub struct PyRowBatchIterator {
    sst_cache: SstPyCache,
    state: Mutex<Option<BatchState>>,
    batch_size: usize,
}

#[pymethods]
impl PyRowBatchIterator {
    fn close(&self) -> PyResult<()> {
        let mut guard = self
            .state
            .lock()
            .map_err(|_| TurboError::value("Iterator lock poisoned"))?;
        *guard = None;
        Ok(())
    }

    fn __iter__(slf: PyRef<'_, Self>) -> PyRef<'_, Self> {
        slf
    }

    fn __next__<'py>(&self, py: Python<'py>) -> PyResult<Option<Bound<'py, PyList>>> {
        let batch_size = self.batch_size;
        let result = py.detach(|| {
            let mut guard = self
                .state
                .lock()
                .map_err(|_| TurboError::value("Iterator lock poisoned"))?;
            let Some(st) = guard.as_mut() else {
                return Ok::<_, TurboError>(None);
            };
            if st.finished && st.pending_row.is_none() {
                *guard = None;
                return Ok(None);
            }
            let mut batch = Vec::with_capacity(batch_size.min(8192));
            while batch.len() < batch_size {
                let row = match st.pending_row.take() {
                    Some(r) => Some(r),
                    None => st.scanner.next_row()?,
                };
                match row {
                    Some(r) => {
                        if !st.skip_empty && st.expected_row < r.row_idx {
                            while st.expected_row < r.row_idx && batch.len() < batch_size {
                                batch.push(ParsedRow {
                                    row_idx: st.expected_row,
                                    cells: Vec::new(),
                                });
                                st.expected_row += 1;
                            }
                            if batch.len() == batch_size {
                                st.pending_row = Some(r);
                                break;
                            }
                        }
                        if st.fixed_width.is_none() && r.cells.len() > st.max_col_seen {
                            st.max_col_seen = r.cells.len();
                        }
                        st.expected_row = r.row_idx + 1;
                        batch.push(r);
                    }
                    None => {
                        st.finished = true;
                        break;
                    }
                }
            }
            let target_width = st.fixed_width.unwrap_or_else(|| {
                st.scanner
                    .dimension_hint()
                    .map_or(st.max_col_seen, |(_, c)| c.max(st.max_col_seen))
            });
            if target_width > 0 {
                for row in &mut batch {
                    if row.cells.len() < target_width {
                        row.cells.resize(target_width, ParsedCell::Empty);
                    }
                }
            }
            if batch.is_empty() {
                *guard = None;
                return Ok(None);
            }
            let wb = Arc::clone(&st.wb);
            if batch
                .iter()
                .any(|r| r.cells.iter().any(|c| matches!(c, ParsedCell::Sst(_))))
            {
                let _ = wb.sst();
            }
            if st.finished && st.pending_row.is_none() {
                *guard = None;
            }
            Ok(Some((wb, batch)))
        })?;

        let Some((wb, rows)) = result else {
            return Ok(None);
        };
        Ok(Some(rows_to_py_list(py, &rows, wb.sst(), &self.sst_cache)?))
    }
}

#[pyfunction]
pub fn open(py: Python<'_>, source: &Bound<'_, PyAny>) -> PyResult<PyReader> {
    PyReader::new(py, source)
}
