//! The `addin!` macro and the implementation of the `xlAuto*` entry points.

use std::sync::{Mutex, PoisonError};

use xllforge_sys::LPXLOPER12;

use crate::boundary::{self, guard};
use crate::host::Excel;
use crate::raw::free_dll_owned;
use crate::registry::{FunctionSpec, Registry};
use crate::{errors, IntoXl, XlError};

/// One per add-in, because each XLL links its own copy of this crate.
static REGISTRY: Mutex<Registry> = Mutex::new(Registry::new());

/// Runs `f` on the registry without holding the lock while Excel is called.
fn with_registry<T>(f: impl FnOnce(&mut Registry) -> T) -> T {
    let lock = || REGISTRY.lock().unwrap_or_else(PoisonError::into_inner);
    let mut registry = std::mem::take(&mut *lock());
    let result = f(&mut registry);
    *lock() = registry;
    result
}

pub fn auto_open(specs: impl FnOnce() -> Vec<FunctionSpec>) -> i32 {
    guard(|| {
        errors::watch_panics();
        // Built first: a panic here must not lose the current registry.
        let specs = specs();
        i32::from(with_registry(|r| r.open(&Excel, &specs)))
    })
    .unwrap_or(0)
}

pub fn auto_close() -> i32 {
    // Excel ignores the result; there is nothing useful to report.
    guard(|| with_registry(|r| r.close(&Excel)));
    guard(errors::clear);
    1
}

/// # Safety
///
/// `oper` must be null or a result of [`boundary::value`] that was not freed yet.
pub unsafe fn auto_free(oper: LPXLOPER12) {
    // SAFETY: forwarded to the caller.
    guard(|| unsafe { free_dll_owned(oper) });
}

/// Excel asks with action 1 for the name to show in the Add-ins dialog.
///
/// # Safety
///
/// `action` must be null or valid for the duration of the call.
pub unsafe fn add_in_manager_info(action: LPXLOPER12, name: &str) -> LPXLOPER12 {
    boundary::value(|| {
        // SAFETY: forwarded to the caller.
        match unsafe { boundary::arg::<i32>(action) }? {
            1 => Ok(name.into_xl()),
            _ => Err(XlError::Value),
        }
    })
}

/// Generates the entry points Excel looks for in an XLL. Use once per add-in.
///
/// `functions` lists either the paths of `#[xl_fn]` functions or, for functions
/// exported by hand, [`FunctionSpec`] expressions:
///
/// ```
/// use xllforge::FunctionSpec;
///
/// xllforge::export_fn! {
///     fn xf_add(a: f64, b: f64) -> f64 { xllforge::boundary::number(|| a + b) }
/// }
///
/// xllforge::addin! {
///     name: "My add-in",
///     functions: [
///         FunctionSpec::new("xf_add", "XF.ADD").type_text("BBB$").args("a,b"),
///     ],
/// }
/// # fn main() {}
/// ```
///
/// Two options may follow, in this order:
///
/// - `diagnostics: "MY"` adds the worksheet functions `MY.LASTERROR` and `MY.ERRORS`,
///   which show the [error log](crate::errors). Without it there are no such functions.
/// - `error_log: 5000` sets how many failures the log keeps, 1000 by default. 0 turns
///   recording off.
///
/// ```
/// # use xllforge::FunctionSpec;
/// xllforge::addin! {
///     name: "My add-in",
///     functions: [FunctionSpec::new("my_add", "MY.ADD").type_text("BBB$")],
///     diagnostics: "MY",
///     error_log: 5000,
/// }
/// # fn main() {}
/// ```
#[macro_export]
macro_rules! addin {
    (@diagnostics $prefix:expr) => {
        const _: () = ::core::assert!(
            $crate::diagnostics::is_valid_prefix($prefix),
            "the diagnostics prefix must start with a letter and contain only letters, digits, `.` and `_`"
        );

        $crate::export_fn! {
            /// # Safety
            /// Called by Excel with a valid argument.
            #[doc(hidden)]
            unsafe fn xllforge_last_error(cell: $crate::LPXLOPER12) -> $crate::LPXLOPER12 {
                // SAFETY: Excel keeps the argument valid during the call.
                unsafe { $crate::diagnostics::last_error(cell) }
            }

            /// # Safety
            /// Called by Excel with a valid argument.
            #[doc(hidden)]
            unsafe fn xllforge_errors(count: $crate::LPXLOPER12) -> $crate::LPXLOPER12 {
                // SAFETY: Excel keeps the argument valid during the call.
                unsafe { $crate::diagnostics::errors(count) }
            }
        }
    };
    (
        name: $name:expr,
        functions: [$($($function:ident)::+),* $(,)?]
        $(, $($option:tt)*)?
    ) => {
        $crate::addin! {
            name: $name,
            functions: [$(<$($function)::+ as $crate::XlFunction>::spec()),*],
            $($($option)*)?
        }
    };
    (
        name: $name:expr,
        functions: [$($function:expr),* $(,)?]
        $(, diagnostics: $prefix:expr)?
        $(, error_log: $capacity:expr)?
        $(,)?
    ) => {
        $($crate::addin! { @diagnostics $prefix })?

        $crate::export_fn! {
            #[allow(non_snake_case)]
            fn xlAutoOpen() -> i32 {
                $($crate::errors::set_capacity($capacity);)?
                $crate::addin::auto_open(|| {
                    ::std::vec![$($function),*]
                        .into_iter()
                        $(.chain($crate::diagnostics::specs($prefix, $name)))?
                        .collect()
                })
            }

            #[allow(non_snake_case)]
            fn xlAutoClose() -> i32 {
                $crate::addin::auto_close()
            }

            // Excel also calls xlAutoOpen and xlAutoClose, which do the work.
            #[allow(non_snake_case)]
            fn xlAutoAdd() -> i32 { 1 }

            #[allow(non_snake_case)]
            fn xlAutoRemove() -> i32 { 1 }

            /// # Safety
            /// Called by Excel with a result this add-in returned.
            #[allow(non_snake_case)]
            unsafe fn xlAutoFree12(oper: $crate::LPXLOPER12) {
                // SAFETY: Excel passes back each xlbitDLLFree result once.
                unsafe { $crate::addin::auto_free(oper) }
            }

            /// # Safety
            /// Called by Excel with a valid argument.
            #[allow(non_snake_case)]
            unsafe fn xlAddInManagerInfo12(action: $crate::LPXLOPER12) -> $crate::LPXLOPER12 {
                // SAFETY: Excel keeps the argument valid during the call.
                unsafe { $crate::addin::add_in_manager_info(action, $name) }
            }
        }
    };
}
