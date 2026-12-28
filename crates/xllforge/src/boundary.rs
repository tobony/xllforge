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

use xllforge_sys::{FP12, LPXLOPER12};

use crate::convert::number as cell_number;
use crate::raw::{into_dll_owned, numbers_into_dll_owned, XlCells, XlRef, XlView};
use crate::{fp12, FromXl, IntoXl, XlError, XlMatrix, XlValue};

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

/// Copies one `K%` argument.
///
/// Excel does not call the function when a cell holds text or an error, so an
/// `Err` only means that there is not enough memory for the copy.
///
/// # Safety
///
/// `fp` must be null or an argument pointer that Excel passed to the current call.
pub unsafe fn matrix_arg(fp: *const FP12) -> Result<XlMatrix, XlError> {
    // SAFETY: Excel keeps arguments valid and unchanged during the call.
    unsafe { fp12::read(fp) }
}

/// Produces the result of a function registered to return `K%`.
///
/// An `Err` or a panic returns null, which Excel shows as `#NUM!` in one cell;
/// use [`value`] to return a specific error. The memory belongs to the current
/// thread and is reused by its next `K%` result.
pub fn matrix(f: impl FnOnce() -> Result<XlMatrix, XlError>) -> *mut FP12 {
    guard(|| f().map(|m| fp12::publish(&m)))
        .and_then(Result::ok)
        .unwrap_or(std::ptr::null_mut())
}

/// One argument of a function that is applied to every cell.
enum Broadcast<'a> {
    Same(Result<f64, XlError>),
    Each(XlCells<'a>),
}

/// Applies `f` to every cell of ranges of the same shape, for a function whose
/// arguments and result are registered as `Q`.
///
/// Single values and 1x1 ranges are combined with every cell. Ranges that differ
/// in shape give one `#VALUE!`. If a cell cannot be read as a number, only that
/// cell of the result is an error and `f` is not called for it. A panic makes the
/// whole result `#VALUE!`.
///
/// # Safety
///
/// Each argument must be null or a pointer that Excel passed to the current call.
pub unsafe fn broadcast<const N: usize>(
    args: [LPXLOPER12; N],
    f: impl Fn([f64; N]) -> Result<f64, XlError>,
) -> LPXLOPER12 {
    let result = guard(|| {
        let mut shape = None;
        let mut mismatch = false;
        let args = args.map(|arg| {
            // SAFETY: Excel keeps arguments valid and unchanged during the call.
            let arg = unsafe { XlRef::from_ptr(arg) };
            match arg.scalar_view() {
                XlView::Multi(cells) => {
                    let this = (cells.rows(), cells.cols());
                    mismatch |= *shape.get_or_insert(this) != this;
                    Broadcast::Each(cells)
                }
                single => Broadcast::Same(cell_number(single)),
            }
        });
        if mismatch {
            return Err(XlError::Value);
        }
        let call = |index: usize| {
            let mut values = [0.0; N];
            for (value, arg) in values.iter_mut().zip(&args) {
                *value = match arg {
                    Broadcast::Same(number) => (*number)?,
                    Broadcast::Each(cells) => cell_number(cells.at(index).view())?,
                };
            }
            f(values)
        };
        match shape {
            Some((rows, cols)) => numbers_into_dll_owned(rows, cols, call),
            None => Ok(into_dll_owned(call(0).into_xl())),
        }
    });
    result
        .unwrap_or(Err(XlError::Value))
        .unwrap_or_else(|e| into_dll_owned(XlValue::Err(e)))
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
    fn matrices_pass_through() {
        let input = XlMatrix::new(1, 2, vec![1.0, f64::NAN]).unwrap();
        let fp = matrix(|| Ok(input));
        // SAFETY: `fp` is valid until the next result, which is made from a copy.
        let doubled = matrix(|| Ok(unsafe { matrix_arg(fp) }?.map(|x| x * 2.0)));
        // SAFETY: as above.
        let doubled = unsafe { matrix_arg(doubled) }.unwrap();
        assert_eq!(doubled.get(0, 0), Some(2.0));
        assert!(doubled[(0, 1)].is_nan());
        assert!(matrix(|| Err(XlError::NA)).is_null());
        assert!(matrix(|| panic!("boom")).is_null());
    }

    fn over<const N: usize>(
        args: [XlValue; N],
        f: impl Fn([f64; N]) -> Result<f64, XlError>,
    ) -> XlValue {
        let mut args = args.map(|a| crate::raw::OwnedOper::new(&a));
        let pointers = args.each_mut().map(|a| a.as_ptr());
        // SAFETY: `args` outlives the call.
        take(unsafe { broadcast(pointers, f) })
    }

    fn grid(rows: usize, cols: usize, cells: Vec<XlValue>) -> XlValue {
        crate::XlArray::new(rows, cols, cells).into_xl()
    }

    #[test]
    fn broadcast_shapes() {
        use XlValue::Num;
        let sub = |[a, b]: [f64; 2]| Ok(a - b);
        let a = || grid(2, 2, vec![Num(10.0), Num(20.0), Num(30.0), Num(40.0)]);
        let b = || grid(2, 2, vec![Num(1.0), Num(2.0), Num(3.0), Num(4.0)]);
        let want = vec![Num(9.0), Num(18.0), Num(27.0), Num(36.0)];
        assert_eq!(over([a(), b()], sub), grid(2, 2, want));
        let want = || grid(2, 2, vec![Num(9.0), Num(19.0), Num(29.0), Num(39.0)]);
        assert_eq!(over([a(), Num(1.0)], sub), want());
        assert_eq!(over([a(), grid(1, 1, vec![Num(1.0)])], sub), want());
        assert_eq!(over([Num(3.0), Num(1.0)], sub), Num(2.0));
        for (rows, cols) in [(4, 1), (1, 4), (2, 1), (1, 2)] {
            let other = grid(rows, cols, vec![Num(1.0); rows * cols]);
            assert_eq!(over([a(), other], sub), XlValue::Err(XlError::Value));
        }
    }

    #[test]
    fn broadcast_errors_stay_in_their_cell() {
        use XlValue::{Bool, Err as Error, Nil, Num};
        let div = |[a, b]: [f64; 2]| match b {
            0.0 => Err(XlError::Div0),
            b if b < 0.0 => Ok(f64::INFINITY),
            _ => Ok(a / b),
        };
        let cells = vec![
            Num(2.0),
            Nil,
            "x".into_xl(),
            Error(XlError::NA),
            Bool(true),
            Num(-1.0),
        ];
        let want = vec![
            Num(3.0),
            Error(XlError::Div0),
            Error(XlError::Value),
            Error(XlError::NA),
            Num(6.0),
            Error(XlError::Num),
        ];
        let divisors = grid(1, 6, cells);
        assert_eq!(over([Num(6.0), divisors.clone()], div), grid(1, 6, want));
        let all = |e| grid(1, 6, vec![Error(e); 6]);
        let omitted = over([XlValue::Missing, divisors.clone()], div);
        assert_eq!(omitted, all(XlError::Value));
        // The first argument that is an error decides.
        assert_eq!(
            over([Error(XlError::Ref), divisors.clone()], div),
            all(XlError::Ref)
        );
        let boom = |_: [f64; 2]| -> Result<f64, XlError> { panic!("boom") };
        assert_eq!(over([Num(1.0), divisors], boom), Error(XlError::Value));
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
