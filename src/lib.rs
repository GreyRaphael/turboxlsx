use pyo3::prelude::*;

pub mod arrow_ffi;
pub mod error;
pub mod py_bridge;
pub mod reader;
pub mod util;
pub mod writer;
pub mod zip_io;

/// High-performance XLSX reader and writer implemented in Rust.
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
