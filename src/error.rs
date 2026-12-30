use thiserror::Error;

/// Unified error type for spreadsheet operations and sandbox checks.
#[derive(Debug, Error)]
pub enum XlsxError {
    #[error("ERR_ACCESS_DENIED: {0}")]
    AccessDenied(String),

    #[error("ERR_INVALID_ARGUMENT: {0}")]
    InvalidArgument(String),

    #[error("ERR_UNSUPPORTED: {0}")]
    Unsupported(String),

    #[error("ERR_IO: {0}")]
    Io(#[from] std::io::Error),

    #[error("ERR_XLSX_FORMAT: {0}")]
    Format(String),
}

impl XlsxError {
    /// Returns the machine-readable NSH error code for this error variant.
    pub fn code(&self) -> &'static str {
        match self {
            Self::AccessDenied(_) => "ERR_ACCESS_DENIED",
            Self::InvalidArgument(_) => "ERR_INVALID_ARGUMENT",
            Self::Unsupported(_) => "ERR_UNSUPPORTED",
            Self::Io(_) => "ERR_IO",
            Self::Format(_) => "ERR_XLSX_FORMAT",
        }
    }
}

#[cfg(feature = "nsh")]
impl From<XlsxError> for nsh_core::prelude::JsError {
    fn from(err: XlsxError) -> Self {
        Self::Error(err.to_string()).with_code(err.code())
    }
}