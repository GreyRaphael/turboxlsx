use pyo3::exceptions::{PyIndexError, PyIOError, PyTypeError, PyValueError};
use pyo3::PyErr;
use std::fmt;

pub type Result<T> = std::result::Result<T, TurboError>;

#[derive(Debug)]
pub enum TurboError {
    Io(std::io::Error),
    Zip(String),
    Value(String),
    Index(String),
    Type(String),
}

impl TurboError {
    pub fn value(msg: impl Into<String>) -> Self {
        Self::Value(msg.into())
    }

    pub fn index(msg: impl Into<String>) -> Self {
        Self::Index(msg.into())
    }

    pub fn type_err(msg: impl Into<String>) -> Self {
        Self::Type(msg.into())
    }
}

impl fmt::Display for TurboError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::Io(e) => write!(f, "IO error: {e}"),
            Self::Zip(msg) => write!(f, "ZIP error: {msg}"),
            Self::Value(msg) => write!(f, "{msg}"),
            Self::Index(msg) => write!(f, "{msg}"),
            Self::Type(msg) => write!(f, "{msg}"),
        }
    }
}

impl std::error::Error for TurboError {}

impl From<std::io::Error> for TurboError {
    fn from(e: std::io::Error) -> Self {
        Self::Io(e)
    }
}

impl From<rawzip::Error> for TurboError {
    fn from(e: rawzip::Error) -> Self {
        Self::Zip(e.to_string())
    }
}

impl From<TurboError> for PyErr {
    fn from(e: TurboError) -> Self {
        match e {
            TurboError::Io(io_err) => PyIOError::new_err(io_err.to_string()),
            TurboError::Zip(msg) => PyValueError::new_err(format!("Invalid xlsx archive: {msg}")),
            TurboError::Value(msg) => PyValueError::new_err(msg),
            TurboError::Index(msg) => PyIndexError::new_err(msg),
            TurboError::Type(msg) => PyTypeError::new_err(msg),
        }
    }
}
