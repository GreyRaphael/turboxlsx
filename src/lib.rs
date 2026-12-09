use pyo3::prelude::*;

pub mod error;
pub mod util;
pub mod zip_io;

/// High-performance XLSX reader and writer implemented in Rust.
#[pymodule]
fn _turboxlsx(_m: &Bound<'_, PyModule>) -> PyResult<()> {
    Ok(())
}
