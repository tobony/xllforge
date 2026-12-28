//! Building blocks for the functions Excel calls.
//!
//! ```
//! use xllforge::{boundary, LPXLOPER12};
//!
//! xllforge::export_fn! {
//!     unsafe fn xf_shout(text: LPXLOPER12) -> LPXLOPER12 {
//!         boundary::value(|| {
//!             // SAFETY: Excel passes a valid argument for the whole call.
//!             let text: String = unsafe { boundary::arg(text) }?;
//!             Ok(text.to_uppercase())
//!         })
//!     }
//! }
//! ```

use std::panic::{catch_unwind, AssertUnwindSafe};

use xllforge_sys::LPXLOPER12;

use crate::raw::{into_dll_owned, XlRef};
use crate::{FromXl, IntoXl, XlError, XlValue};

/// Runs `f`, turning a panic into `None` so that it never unwinds into Excel.
pub(crate) fn guard<T>(f: impl FnOnce() -> T) -> Option<T> {
    match catch_unwind(AssertUnwindSafe(f)) {
        Ok(value) => Some(value),
        Err(payload) => {
            // Dropping a custom payload can panic again; give up on that one.
            if let Err(second) = catch_unwind(AssertUnwindSafe(|| drop(payload))) {
                std::mem::forget(second);
            }
            None
        }
    }
}

/// Converts one `Q` argument.
///
/// # Safety
///
/// `oper` must be null or an argument pointer that Excel passed to the current call.
pub unsafe fn arg<T: FromXl>(oper: LPXLOPER12) -> Result<T, XlError> {
    // SAFETY: Excel keeps arguments valid and unchanged during the call, and
    // the converted value does not borrow from them.
    T::from_xl(unsafe { XlRef::from_ptr(oper) })
}

/// Produces the result of a function registered to return `Q`.
///
/// An `Err` becomes that worksheet error and a panic becomes `#VALUE!`. The
/// result is heap-allocated; Excel hands it to `xlAutoFree12` after copying it.
pub fn value<R: IntoXl>(f: impl FnOnce() -> Result<R, XlError>) -> LPXLOPER12 {
    guard(|| into_dll_owned(f().into_xl()))
        .unwrap_or_else(|| into_dll_owned(XlValue::Err(XlError::Value)))
}

/// Produces the result of a function registered to return `B`.
///
/// A plain double cannot carry an error value, so a panic returns NaN. Use
/// [`value`] when the function must be able to report `#VALUE!`.
pub fn number(f: impl FnOnce() -> f64) -> f64 {
    guard(f).unwrap_or(f64::NAN)
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::raw::free_dll_owned;

    fn take(oper: LPXLOPER12) -> XlValue {
        // SAFETY: `oper` was just returned by `value` and is freed once.
        unsafe {
            assert_ne!((*oper).xltype & xllforge_sys::xlbitDLLFree, 0);
            let value = XlRef::from_ptr(oper).to_value();
            free_dll_owned(oper);
            value
        }
    }

    #[test]
    fn results_and_errors_are_returned() {
        assert_eq!(take(value(|| Ok("hi"))), XlValue::Str("hi".into()));
        assert_eq!(
            take(value(|| Err::<f64, _>(XlError::Div0))),
            XlValue::Err(XlError::Div0)
        );
    }

    #[test]
    fn panics_do_not_escape() {
        struct Bomb;
        impl Drop for Bomb {
            fn drop(&mut self) {
                panic!("payload drop");
            }
        }
        let value_error = XlValue::Err(XlError::Value);
        assert_eq!(
            take(value(|| -> Result<f64, _> { panic!("boom") })),
            value_error
        );
        let bomb = || -> Result<f64, _> { std::panic::panic_any(Bomb) };
        assert_eq!(take(value(bomb)), value_error);
        assert!(number(|| panic!("boom")).is_nan());
    }

    #[test]
    fn unrepresentable_results_become_errors() {
        assert_eq!(
            take(value(|| Ok(f64::INFINITY))),
            XlValue::Err(XlError::Num)
        );
        assert_eq!(
            take(value(|| Ok(Vec::<f64>::new()))),
            XlValue::Err(XlError::Value)
        );
        let too_tall = vec![0.0; crate::MAX_ROWS + 1];
        assert_eq!(take(value(|| Ok(too_tall))), XlValue::Err(XlError::Value));
    }
}
