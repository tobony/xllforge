//! Native Excel XLL add-ins: worksheet functions for 32-bit and 64-bit Excel.
//!
//! An add-in is a `cdylib` that exports its functions with [`export_fn!`] and lists
//! them in [`addin!`]. The [`boundary`] module converts arguments and results.

#![deny(unsafe_op_in_unsafe_fn)]

#[doc(hidden)]
pub mod addin;
pub mod boundary;
mod convert;
mod export;
mod raw;
mod registry;
mod value;

pub use convert::{FromXl, IntoXl};
pub use export::exported_name;
pub use raw::{XlCells, XlRef, XlView, MAX_STR_UNITS};
pub use registry::{type_text, AbiType, FunctionSpec, Registry};
pub use value::{XlArray, XlError, XlValue, MAX_COLS, MAX_ROWS};
pub use xllforge_sys::{LPXLOPER12, XLOPER12};

#[cfg(feature = "macros")]
#[allow(unused_imports)]
pub use xllforge_macros::*;
