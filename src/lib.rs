//! Ultra-fast pure-Rust library (with optional Python bindings) for reading and writing `.xlsx` files.
//!
//! # Quick Start
//!
//! ```rust
//! use turboxlsx::{
//!     CellValue, ColumnData, NanPolicy, ParsedCell, ReadOptions, StringArena, WorkbookReader,
//!     WorkbookWriter,
//! };
//!
//! # fn main() -> turboxlsx::Result<()> {
//! // 1. Write columnar & streaming sheets to in-memory bytes (or `save_to_file("out.xlsx")`)
//! let mut writer = WorkbookWriter::new(1, false, NanPolicy::Empty)?;
//!
//! let s0 = writer.add_sheet("Metrics", vec!["id".into(), "score".into(), "tag".into()])?;
//! writer.add_column(s0, ColumnData::Ints(vec![1, 2, 3]), None)?;
//! writer.add_column(s0, ColumnData::Floats(vec![98.5, 87.0, 92.25]), None)?;
//! let mut tags = StringArena::with_capacity(3, 8);
//! tags.push("a");
//! tags.push("b");
//! tags.push_none();
//! writer.add_column(s0, ColumnData::Strings(tags), None)?;
//!
//! let s1 = writer.add_sheet("Logs", vec!["step".into(), "msg".into()])?;
//! writer.write_row(s1, &[CellValue::Int(1), CellValue::Str("started".into())])?;
//! writer.write_row(s1, &[CellValue::Int(2), CellValue::Str("done".into())])?;
//!
//! let xlsx_bytes = writer.save_to_bytes()?;
//!
//! // 2. Read back with lazy open, early-exit row slicing, and column projection
//! let reader = WorkbookReader::open_bytes(xlsx_bytes)?;
//! assert_eq!(reader.sheet_names(), vec!["Metrics", "Logs"]);
//!
//! let opts = ReadOptions {
//!     start_row: 1,
//!     end_row: Some(3),
//!     columns: Some(vec![0, 1]),
//!     ..Default::default()
//! };
//! let (rows, width) = reader.read_all_rows(0, opts)?;
//! assert_eq!(width, 2);
//! assert_eq!(rows.len(), 2);
//! assert!(matches!(rows[0].cells[0], ParsedCell::Int(1)));
//! # Ok(())
//! # }
//! ```

#[cfg(feature = "python")]
pub mod arrow_ffi;
pub mod error;
#[cfg(feature = "python")]
pub mod py_bridge;
pub mod reader;
pub mod util;
pub mod writer;
pub mod zip_io;

pub use error::{Result, TurboError};
pub use reader::metadata::SheetInfo;
pub use reader::sheet::{ParsedCell, ParsedRow, ReadOptions, SheetScanner};
pub use reader::sst::SharedStrings;
pub use reader::WorkbookReader;
pub use util::date::ExcelDateTime;
pub use writer::column::{CellValue, ColumnData, StringArena};
pub use writer::xml_gen::{NanPolicy, SheetOptions};
pub use writer::WorkbookWriter;

#[cfg(feature = "python")]
use pyo3::prelude::*;

/// High-performance XLSX reader and writer implemented in Rust.
#[cfg(feature = "python")]
#[pymodule]
fn _turboxlsx(m: &Bound<'_, PyModule>) -> PyResult<()> {
    m.add_class::<py_bridge::write_conv::PyWriter>()?;
    m.add_class::<py_bridge::write_conv::PySheetWriter>()?;
    m.add_class::<py_bridge::read_conv::PyReader>()?;
    m.add_class::<py_bridge::read_conv::PySheetReader>()?;
    m.add_class::<py_bridge::read_conv::PyRowBatchIterator>()?;
    m.add_class::<arrow_ffi::PyArrowTable>()?;
    m.add_function(wrap_pyfunction!(py_bridge::read_conv::open, m)?)?;
    Ok(())
}
