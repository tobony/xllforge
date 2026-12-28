//! Raw ABI of the Excel 12 C API, as used by XLL add-ins.
//!
//! Names follow Microsoft's C names so they can be looked up in the Excel SDK
//! documentation. The types compile on every OS; only the lookup of Excel's
//! callback in [`excel12v`] is Windows-specific.

#![deny(unsafe_op_in_unsafe_fn)]
#![allow(non_camel_case_types, non_snake_case, non_upper_case_globals)]

mod callback;
mod constants;
mod system;
mod types;

pub use callback::excel12v;
pub use constants::*;
pub use system::{debug_listening, debug_output, format_local_time, ModuleReference};
pub use types::*;
