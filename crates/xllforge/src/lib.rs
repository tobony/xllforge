//! Native Excel XLL add-ins: worksheet functions for 32-bit and 64-bit Excel.
//!
//! An add-in is a `cdylib` that marks its functions with `#[xl_fn]` and lists them in
//! [`addin!`]. To write the exported functions by hand instead, use [`export_fn!`]
//! and the [`boundary`] module.

#![deny(unsafe_op_in_unsafe_fn)]

#[doc(hidden)]
pub mod addin;
#[cfg(feature = "async")]
#[doc(hidden)]
pub mod asynchronous;
pub mod boundary;
mod convert;
#[doc(hidden)]
pub mod diagnostics;
pub mod errors;
mod export;
mod failure;
mod fp12;
mod host;
mod matrix;
mod raw;
mod registry;
#[cfg(feature = "rtd")]
pub mod rtd;
mod value;

#[cfg(feature = "async")]
pub use asynchronous::CancelToken;
pub use convert::{FromXl, IntoXl};
pub use export::exported_name;
pub use failure::{OrXl, XlFailure};
pub use matrix::XlMatrix;
pub use raw::{XlCells, XlRef, XlView, MAX_STR_UNITS};
pub use registry::{type_text, AbiType, FunctionSpec, Registry, XlFunction};
pub use value::{XlArray, XlError, XlValue, MAX_COLS, MAX_ROWS};
pub use xllforge_sys::{FP12, LPXLOPER12, XLOPER12};

/// ```
/// #![forbid(unsafe_code)]
/// use xllforge::{xl_fn, XlError};
///
/// #[xl_fn(name = "MY.DIV", help = "Divides a by b", args(a = "Dividend", b = "Divisor"))]
/// fn div(a: f64, b: f64) -> Result<f64, XlError> {
///     if b == 0.0 { Err(XlError::Div0) } else { Ok(a / b) }
/// }
///
/// xllforge::addin! { name: "My add-in", functions: [div] }
/// # fn main() {}
/// ```
#[cfg(feature = "macros")]
pub use xllforge_macros::xl_fn;
