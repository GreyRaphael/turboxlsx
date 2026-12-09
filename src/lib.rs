use pyo3::prelude::*;

pub mod error;
pub mod py_bridge;
pub mod util;
pub mod writer;
pub mod zip_io;

/// High-performance XLSX reader and writer implemented in Rust.
#[pymodule]
fn _turboxlsx(m: &Bound<'_, PyModule>) -> PyResult<()> {
    m.add_class::<py_bridge::write_conv::PyWriter>()?;
    m.add_class::<py_bridge::write_conv::PySheetWriter>()?;
    Ok(())
}
