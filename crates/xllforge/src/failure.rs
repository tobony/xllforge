//! Errors with an explanation.

use std::fmt;

use crate::XlError;

/// A worksheet error and a message that says why.
///
/// The cell shows the error. The message goes to the [error log](crate::errors), where
/// users find it with the functions that `diagnostics` in [`addin!`](crate::addin) adds.
///
/// ```
/// use xllforge::{XlError, XlFailure};
///
/// fn density(pressure: f64) -> Result<f64, XlFailure> {
///     if !(0.0..=100.0).contains(&pressure) {
///         let message = format!("pressure {pressure} MPa is outside 0..100");
///         return Err(XlFailure::new(XlError::Num, message));
///     }
///     Ok(1000.0 + pressure * 0.45)
/// }
/// # assert!(density(150.0).is_err());
/// ```
///
/// `?` turns an [`XlError`] into a failure without a message, and a `String` or
/// `&str` into `#VALUE!` with that message. For other error types use
/// [`or_xl`](OrXl::or_xl), or implement `From<YourError> for XlFailure`; a function can
/// then return `Result<T, YourError>` itself.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct XlFailure {
    error: XlError,
    message: String,
}

impl XlFailure {
    pub fn new(error: XlError, message: impl Into<String>) -> Self {
        Self {
            error,
            message: message.into(),
        }
    }

    /// What the cell shows.
    pub fn error(&self) -> XlError {
        self.error
    }

    /// Empty if the failure was made from a plain [`XlError`].
    pub fn message(&self) -> &str {
        &self.message
    }

    pub(crate) fn into_message(self) -> String {
        self.message
    }
}

impl fmt::Display for XlFailure {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        if self.message.is_empty() {
            self.error.fmt(f)
        } else {
            write!(f, "{}: {}", self.error, self.message)
        }
    }
}

impl std::error::Error for XlFailure {}

impl From<XlError> for XlFailure {
    fn from(error: XlError) -> Self {
        Self::new(error, String::new())
    }
}

/// `#VALUE!` with this message.
impl From<String> for XlFailure {
    fn from(message: String) -> Self {
        Self::new(XlError::Value, message)
    }
}

/// `#VALUE!` with this message.
impl From<&str> for XlFailure {
    fn from(message: &str) -> Self {
        Self::new(XlError::Value, message)
    }
}

/// Converts any printable error into an [`XlFailure`].
///
/// ```
/// use xllforge::{OrXl, XlError, XlFailure};
///
/// fn parse(text: &str) -> Result<f64, XlFailure> {
///     text.parse::<f64>().or_xl(XlError::Value)
/// }
/// assert_eq!(parse("x").unwrap_err().message(), "invalid float literal");
/// ```
pub trait OrXl<T> {
    /// The cell shows `error`; the message is the text of the original error.
    fn or_xl(self, error: XlError) -> Result<T, XlFailure>;
}

impl<T, E: fmt::Display> OrXl<T> for Result<T, E> {
    fn or_xl(self, error: XlError) -> Result<T, XlFailure> {
        self.map_err(|e| XlFailure::new(error, e.to_string()))
    }
}
