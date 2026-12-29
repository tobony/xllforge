//! Building blocks for the functions Excel calls.
//!
//! ```
//! use xllforge::{boundary::Function, LPXLOPER12};
//!
//! xllforge::export_fn! {
//!     unsafe fn xf_shout(text: LPXLOPER12) -> LPXLOPER12 {
//!         let function = Function::new("XF.SHOUT");
//!         function.value(|| {
//!             // SAFETY: Excel passes a valid argument for the whole call.
//!             let text: String = unsafe { function.arg(text, "text") }?;
//!             Ok(text.to_uppercase())
//!         })
//!     }
//! }
//! ```
//!
//! [`Function`] writes failures to the [error log](crate::errors). The free functions of
//! this module do the same work without recording anything.

use std::any::Any;
use std::cell::{Cell, RefCell};
use std::panic::{catch_unwind, AssertUnwindSafe};

use xllforge_sys::{FP12, LPXLOPER12};

use crate::convert::number as cell_number;
use crate::raw::{into_dll_owned, into_result, numbers_into_dll_owned, XlCells, XlRef, XlView};
use crate::{errors, fp12, FromXl, IntoXl, XlError, XlFailure, XlMatrix, XlValue};

/// Runs `f`, turning a panic into `None` so that it never unwinds into Excel.
pub(crate) fn guard<T>(f: impl FnOnce() -> T) -> Option<T> {
    catch(f, |_| ()).ok()
}

/// Runs `f` and gives the payload of a panic to `describe`.
pub(crate) fn catch<T, P>(
    f: impl FnOnce() -> T,
    describe: impl FnOnce(&(dyn Any + Send)) -> P,
) -> Result<T, P> {
    catch_unwind(AssertUnwindSafe(f)).map_err(|payload| {
        let description = describe(&*payload);
        // Dropping a custom payload can panic again; give up on that one.
        if let Err(second) = catch_unwind(AssertUnwindSafe(|| drop(payload))) {
            std::mem::forget(second);
        }
        description
    })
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
/// result is heap-allocated; Excel hands it to `xlAutoFree12` after copying it. For
/// single numbers and errors, [`Function::value`] is many times as fast.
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

/// An error that [`Function`] has already dealt with. Only its methods create one.
#[derive(Clone, Copy, Debug)]
pub struct Reported(XlError);

/// A worksheet function that records why its calls fail. Its exported function wraps
/// everything it does in one of the methods that produce a result.
///
/// An argument that is itself an error value is passed on without an entry: the
/// function that caused it has recorded it, or Excel shows the reason.
#[derive(Clone, Copy, Debug)]
pub struct Function {
    pub(crate) name: &'static str,
}

impl Function {
    /// `name` is the worksheet name.
    pub const fn new(name: &'static str) -> Self {
        Self { name }
    }

    fn report(self, failure: XlFailure) -> Reported {
        self.report_shape(failure, (1, 1))
    }

    fn report_shape(self, failure: XlFailure, shape: (usize, usize)) -> Reported {
        let error = failure.error();
        errors::record(self.name, failure, shape);
        Reported(error)
    }

    /// Runs the function. `shown` is what the cell shows after a panic.
    pub(crate) fn run<T>(
        self,
        shown: XlError,
        f: impl FnOnce() -> Result<T, Reported>,
    ) -> Result<T, XlError> {
        #[cfg(feature = "rtd")]
        let _scope = crate::rtd::CallScope::enter();
        match catch(f, errors::panic_message) {
            Ok(result) => result.map_err(|Reported(error)| error),
            Err(message) => Err(self.report(XlFailure::new(shown, message)).0),
        }
    }

    /// Converts one `Q` argument, called `name` in messages.
    ///
    /// # Safety
    ///
    /// `oper` must be null or an argument pointer that Excel passed to the current call.
    pub unsafe fn arg<T: FromXl>(self, oper: LPXLOPER12, name: &str) -> Result<T, Reported> {
        // SAFETY: Excel keeps arguments valid and unchanged during the call, and
        // the converted value does not borrow from them.
        let x = unsafe { XlRef::from_ptr(oper) };
        T::from_xl(x).map_err(|error| {
            if passes_on(x, error) {
                Reported(error)
            } else {
                self.report(XlFailure::new(error, describe_argument(name, x)))
            }
        })
    }

    /// Copies one `K%` argument; see [`matrix_arg`].
    ///
    /// # Safety
    ///
    /// `fp` must be null or an argument pointer that Excel passed to the current call.
    pub unsafe fn matrix_arg(self, fp: *const FP12, name: &str) -> Result<XlMatrix, Reported> {
        // SAFETY: forwarded to the caller.
        unsafe { matrix_arg(fp) }.map_err(|error| {
            let message = format!("argument {name}: cannot copy the block of numbers");
            self.report(XlFailure::new(error, message))
        })
    }

    /// Produces a `Q` result, like the free function [`value`].
    ///
    /// Only texts and arrays are heap-allocated. Any other result is in memory of the
    /// current thread, which its next result overwrites, whichever function returns it.
    /// Passing it to `xlAutoFree12` is allowed and does nothing.
    pub fn value<R: IntoXl>(self, f: impl FnOnce() -> Result<R, Reported>) -> LPXLOPER12 {
        self.run(XlError::Value, || {
            let value = f()?.into_result().map_err(|failure| self.report(failure))?;
            if let Some(failure) = value.unreturnable() {
                self.report(failure);
            }
            Ok(into_result(value))
        })
        .unwrap_or_else(|error| into_result(XlValue::Err(error)))
    }

    /// Produces a `B` result, like the free function [`number`].
    pub fn number(self, f: impl FnOnce() -> Result<f64, Reported>) -> f64 {
        self.run(XlError::Num, || {
            let number = f()?;
            if !number.is_finite() {
                self.report(not_finite(number));
            }
            Ok(number)
        })
        .unwrap_or(f64::NAN)
    }

    /// Produces a `K%` result, like the free function [`matrix`]. Single cells that
    /// hold NaN or infinity are not recorded.
    pub fn matrix(self, f: impl FnOnce() -> Result<XlMatrix, Reported>) -> *mut FP12 {
        self.run(XlError::Num, || Ok(fp12::publish(&f()?)))
            .unwrap_or(std::ptr::null_mut())
    }

    /// Applies `f` to every cell, like the free function [`broadcast`]. The failures of
    /// one call make one entry, with the message of the first and the number of others.
    /// A single number or error is returned like by [`value`](Self::value).
    ///
    /// # Safety
    ///
    /// Each argument must be null or a pointer that Excel passed to the current call.
    pub unsafe fn broadcast<const N: usize, E: Into<XlFailure>>(
        self,
        args: [LPXLOPER12; N],
        names: [&str; N],
        f: impl Fn([f64; N]) -> Result<f64, E>,
    ) -> LPXLOPER12 {
        let first = RefCell::new(None);
        let count = Cell::new(0_usize);
        let shape = Cell::new((1, 1));
        let result = catch(
            || {
                let failed = |index, failure: XlFailure| {
                    count.set(count.get() + 1);
                    first.borrow_mut().get_or_insert((index, failure));
                };
                // SAFETY: forwarded to the caller.
                unsafe { broadcast_cells(args, names, f, &shape, failed, into_result) }
            },
            errors::panic_message,
        );
        if let Err(message) = result {
            let Reported(error) = self.report(XlFailure::new(XlError::Value, message));
            return into_result(XlValue::Err(error));
        }
        if let Some((index, failure)) = first.take() {
            self.report_shape(
                summary(index, failure, count.get(), shape.get()),
                shape.get(),
            );
        }
        result.unwrap_or_else(|_| into_result(XlValue::Err(XlError::Value)))
    }
}

/// Whether `error` was already in the argument.
fn passes_on(x: XlRef<'_>, error: XlError) -> bool {
    let same = |x: XlRef<'_>| matches!(x.view(), XlView::Err(e) if e == error);
    match x.view() {
        XlView::Multi(cells) => cells.iter().any(same),
        _ => same(x),
    }
}

/// Says what was passed; why it does not fit is clear from the parameter.
fn describe_argument(name: &str, x: XlRef<'_>) -> String {
    let what = match x.scalar_view() {
        XlView::Missing => return format!("argument {name} is missing"),
        XlView::Multi(cells) => {
            let (rows, cols) = (cells.rows(), cells.cols());
            let text = cells
                .iter()
                .position(|c| matches!(c.view(), XlView::Str(_)));
            let place = text.map_or(String::new(), |i| {
                format!(
                    " with text in row {}, column {}",
                    i / cols + 1,
                    i % cols + 1
                )
            });
            format!("a range of {rows}x{cols} cells{place}")
        }
        XlView::Str(units) => {
            const SHOWN: usize = 40;
            let text = String::from_utf16_lossy(&units[..units.len().min(SHOWN)]);
            let more = if units.len() > SHOWN { "…" } else { "" };
            format!("the text \"{text}{more}\"")
        }
        XlView::Num(n) => format!("the number {n}"),
        XlView::Int(i) => format!("the number {i}"),
        XlView::Bool(b) => String::from(if b { "TRUE" } else { "FALSE" }),
        XlView::Nil => "an empty cell".into(),
        XlView::Err(e) => format!("the error {e}"),
    };
    format!("argument {name}: cannot use {what}")
}

pub(crate) fn not_finite(number: f64) -> XlFailure {
    XlFailure::new(
        XlError::Num,
        format!("the result is not a finite number ({number})"),
    )
}

/// Adds the place and the number of other failures to the first one of a range.
fn summary(index: usize, first: XlFailure, count: usize, shape: (usize, usize)) -> XlFailure {
    let (rows, cols) = shape;
    if (rows, cols) == (1, 1) {
        return first;
    }
    let (row, col) = (index / cols + 1, index % cols + 1);
    let mut message = format!("row {row}, column {col}: ");
    match first.message() {
        "" => message.push_str(&first.error().to_string()),
        text => message.push_str(text),
    }
    match count - 1 {
        0 => {}
        1 => message.push_str(" (1 other cell failed)"),
        others => message.push_str(&format!(" ({others} other cells failed)")),
    }
    XlFailure::new(first.error(), message)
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
    let shape = Cell::new((1, 1));
    // SAFETY: forwarded to the caller.
    guard(|| unsafe { broadcast_cells(args, [""; N], f, &shape, |_, _| (), into_dll_owned) })
        .unwrap_or_else(|| into_dll_owned(XlValue::Err(XlError::Value)))
}

/// Calls `failed` with the position and the reason of each new failure, and sets
/// `shape` to that of the result. `single` returns a result of one cell.
///
/// # Safety
///
/// Each argument must be null or a pointer that Excel passed to the current call.
unsafe fn broadcast_cells<const N: usize, E: Into<XlFailure>>(
    args: [LPXLOPER12; N],
    names: [&str; N],
    f: impl Fn([f64; N]) -> Result<f64, E>,
    shape: &Cell<(usize, usize)>,
    failed: impl Fn(usize, XlFailure),
    single: fn(XlValue) -> LPXLOPER12,
) -> LPXLOPER12 {
    // SAFETY: Excel keeps arguments valid and unchanged during the call.
    let opers = args.map(|arg| unsafe { XlRef::from_ptr(arg) });
    let mut common = None;
    let mut mismatch = false;
    let args = opers.map(|oper| match oper.scalar_view() {
        XlView::Multi(cells) => {
            let this = (cells.rows(), cells.cols());
            mismatch |= *common.get_or_insert(this) != this;
            Broadcast::Each(cells)
        }
        single => Broadcast::Same(cell_number(single)),
    });
    let fail = |failure: XlFailure| {
        let error = failure.error();
        failed(0, failure);
        single(XlValue::Err(error))
    };
    if mismatch {
        let message = "the ranges differ in shape; use equal ranges or single values";
        return fail(XlFailure::new(XlError::Value, message));
    }
    if let Some(common) = common {
        shape.set(common);
    }
    let call = |index: usize| {
        let mut values = [0.0; N];
        for (i, value) in values.iter_mut().enumerate() {
            let (cell, number) = match &args[i] {
                Broadcast::Same(number) => (opers[i], *number),
                Broadcast::Each(cells) => (cells.at(index), cell_number(cells.at(index).view())),
            };
            *value = match number {
                Ok(number) => number,
                Err(error) => {
                    if !passes_on(cell, error) {
                        failed(
                            index,
                            XlFailure::new(error, describe_argument(names[i], cell)),
                        );
                    }
                    return Err(error);
                }
            };
        }
        match f(values) {
            Ok(number) => {
                if !number.is_finite() {
                    failed(index, not_finite(number));
                }
                Ok(number)
            }
            Err(e) => {
                let failure = e.into();
                let error = failure.error();
                failed(index, failure);
                Err(error)
            }
        }
    };
    match common {
        Some((rows, cols)) => numbers_into_dll_owned(rows, cols, call).unwrap_or_else(|error| {
            fail(XlFailure::new(error, "not enough memory for the result"))
        }),
        None => single(call(0).into_xl()),
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::errors::tests::{exclusive, of};
    use crate::raw::free_dll_owned;

    fn take(oper: LPXLOPER12) -> XlValue {
        // SAFETY: `oper` was just returned by `value` and is freed once.
        unsafe {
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

    const PROBE: Function = Function::new("B.PROBE");

    /// Runs `f` and returns its result with the entries it made, newest first.
    fn logged<T>(f: impl FnOnce() -> T) -> (T, Vec<(XlError, String)>) {
        let _alone = exclusive();
        let result = f();
        let entries = of("B.PROBE").into_iter().map(|r| (r.error, r.message));
        (result, entries.collect())
    }

    #[test]
    fn failures_are_recorded_once() {
        let hot = || Err::<f64, _>(XlFailure::new(XlError::Num, "too hot"));
        let (value, log) = logged(|| take(PROBE.value(|| Ok(hot()))));
        assert_eq!(value, XlValue::Err(XlError::Num));
        assert_eq!(log, [(XlError::Num, "too hot".into())]);
        let plain = || Err::<f64, _>(XlError::NA);
        let (_, log) = logged(|| take(PROBE.value(|| Ok(plain()))));
        assert_eq!(log, [(XlError::NA, String::new())]);
        let (value, log) = logged(|| take(PROBE.value(|| Ok(1.0))));
        assert_eq!((value, log), (XlValue::Num(1.0), vec![]));
        // The free function does not record.
        let (_, log) = logged(|| take(value_of_error()));
        assert!(log.is_empty());
    }

    /// Each thread must see its own results, although other threads return theirs between
    /// the call and the reading.
    #[test]
    fn threads_do_not_share_results() {
        const THREADS: usize = 8;
        // Records nothing: the error comes from the argument.
        let root = |x: XlValue| {
            let mut x = crate::raw::OwnedOper::new(&x);
            PROBE.value(|| {
                // SAFETY: `x` outlives the call.
                let x: f64 = unsafe { PROBE.arg(x.as_ptr(), "x") }?;
                Ok(x.sqrt())
            })
        };
        let step = std::sync::Barrier::new(THREADS);
        std::thread::scope(|scope| {
            for thread in 0..THREADS {
                let (step, root) = (&step, &root);
                scope.spawn(move || {
                    for i in 0..2000 {
                        let n = (i * THREADS + thread) as f64;
                        let error = i % 3 == 0;
                        let result = root(match error {
                            true if thread % 2 == 0 => XlValue::Err(XlError::NA),
                            true => XlValue::Err(XlError::Div0),
                            false => XlValue::Num(n * n),
                        });
                        step.wait();
                        let want = match error {
                            true if thread % 2 == 0 => XlValue::Err(XlError::NA),
                            true => XlValue::Err(XlError::Div0),
                            false => XlValue::Num(n),
                        };
                        assert_eq!(take(result), want);
                        step.wait();
                    }
                });
            }
        });
    }

    fn value_of_error() -> LPXLOPER12 {
        value(|| Err::<f64, _>(XlError::NA))
    }

    #[test]
    fn results_that_excel_cannot_show_are_recorded() {
        let (_, log) = logged(|| take(PROBE.value(|| Ok(f64::NAN))));
        assert_eq!(log[0].1, "the result is not a finite number (NaN)");
        let (_, log) = logged(|| PROBE.number(|| Ok(f64::INFINITY)));
        assert_eq!(log[0].1, "the result is not a finite number (inf)");
        let (_, log) = logged(|| take(PROBE.value(|| Ok(Vec::<f64>::new()))));
        assert_eq!(
            log[0].1,
            "the result has 0x1 cells, which a worksheet cannot hold"
        );
    }

    #[test]
    fn panics_are_recorded_with_their_location() {
        errors::watch_panics();
        let boom = || -> Result<f64, Reported> { panic!("boom {}", 1) };
        let (value, log) = logged(|| take(PROBE.value(boom)));
        assert_eq!(value, XlValue::Err(XlError::Value));
        assert_eq!(log[0].0, XlError::Value);
        assert!(log[0].1.starts_with("panic: boom 1 ("), "{log:?}");
        assert!(log[0].1.contains("boundary.rs:"), "{log:?}");
        let (number, log) = logged(|| PROBE.number(boom));
        assert!(number.is_nan());
        assert_eq!(log[0].0, XlError::Num);
        let (block, log) = logged(|| PROBE.matrix(|| panic!("static")));
        assert!(block.is_null());
        assert!(log[0].1.starts_with("panic: static ("), "{log:?}");
        let odd = || -> Result<f64, Reported> { std::panic::panic_any(7) };
        let (_, log) = logged(|| PROBE.number(odd));
        assert!(log[0].1.starts_with("panic: no message"), "{log:?}");
    }

    #[test]
    fn arguments_are_explained() {
        fn read<T: FromXl>(value: XlValue) -> Vec<(XlError, String)> {
            let mut oper = crate::raw::OwnedOper::new(&value);
            // SAFETY: `oper` outlives the call.
            let (result, log) = logged(|| unsafe { PROBE.arg::<T>(oper.as_ptr(), "x") }.map(drop));
            assert!(result.is_err());
            log
        }
        let text = |log: Vec<(XlError, String)>| log[0].1.clone();
        assert_eq!(
            text(read::<f64>("5".into_xl())),
            "argument x: cannot use the text \"5\""
        );
        assert_eq!(text(read::<f64>(XlValue::Missing)), "argument x is missing");
        let big = read::<i32>(XlValue::Num(3e9));
        assert_eq!(big[0].0, XlError::Num);
        assert_eq!(text(big), "argument x: cannot use the number 3000000000");
        let cells = vec![XlValue::Num(1.0), XlValue::Nil, XlValue::Nil, "a".into_xl()];
        assert_eq!(
            text(read::<Vec<f64>>(grid(2, 2, cells))),
            "argument x: cannot use a range of 2x2 cells with text in row 2, column 2"
        );
        let long = text(read::<f64>("a".repeat(50).into_xl()));
        assert_eq!(
            long,
            format!("argument x: cannot use the text \"{}…\"", "a".repeat(40))
        );
        // Errors from other cells have their own entry already.
        assert!(read::<f64>(XlValue::Err(XlError::NA)).is_empty());
        let cells = vec![XlValue::Num(1.0), XlValue::Err(XlError::Ref)];
        assert!(read::<Vec<f64>>(grid(1, 2, cells)).is_empty());
    }

    #[test]
    fn a_broadcast_call_makes_one_entry() {
        use XlValue::{Err as Error, Num};
        let root = |[x]: [f64; 1]| match x {
            x if x < 0.0 => Err(XlFailure::new(XlError::Num, format!("{x} is negative"))),
            x => Ok(x.sqrt()),
        };
        let run = |value: XlValue| {
            let mut oper = crate::raw::OwnedOper::new(&value);
            // SAFETY: `oper` outlives the call.
            logged(|| take(unsafe { PROBE.broadcast([oper.as_ptr()], ["x"], root) }))
        };
        let cells = vec![
            Num(4.0),
            Error(XlError::NA),
            Num(-1.0),
            Num(-2.0),
            "a".into_xl(),
            Num(9.0),
        ];
        let (value, log) = run(grid(2, 3, cells));
        let want = vec![
            Num(2.0),
            Error(XlError::NA),
            Error(XlError::Num),
            Error(XlError::Num),
            Error(XlError::Value),
            Num(3.0),
        ];
        assert_eq!(value, grid(2, 3, want));
        let message = "row 1, column 3: -1 is negative (2 other cells failed)";
        assert_eq!(log, [(XlError::Num, message.into())]);
        let (_, log) = run(Num(-1.0));
        assert_eq!(log[0].1, "-1 is negative");
        let (_, log) = run("a".into_xl());
        assert_eq!(log[0].1, "argument x: cannot use the text \"a\"");
        assert!(run(Error(XlError::NA)).1.is_empty());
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
