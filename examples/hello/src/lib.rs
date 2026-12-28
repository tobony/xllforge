//! Example add-in with hand-written export thunks.
//!
//! Each worksheet function is a plain Rust function plus a thunk that converts
//! between it and Excel. The thunk's signature must match the type text.

#![deny(unsafe_op_in_unsafe_fn)]

use xllforge::{boundary, FunctionSpec, XlError, LPXLOPER12, MAX_ROWS};

fn add(a: f64, b: f64) -> f64 {
    a + b
}

fn hello(name: &str) -> String {
    format!("Hello, {name}!")
}

fn safe_div(a: f64, b: f64) -> Result<f64, XlError> {
    if b == 0.0 {
        Err(XlError::Div0)
    } else {
        Ok(a / b)
    }
}

fn sum(range: &[Vec<f64>]) -> f64 {
    range.iter().flatten().sum()
}

fn seq(n: i32) -> Result<Vec<f64>, XlError> {
    match usize::try_from(n) {
        Ok(1..=MAX_ROWS) => Ok((1..=n).map(f64::from).collect()),
        _ => Err(XlError::Num),
    }
}

fn add_or_default(x: f64, y: Option<f64>) -> f64 {
    x + y.unwrap_or(10.0)
}

xllforge::export_fn! {
    fn xf_add(a: f64, b: f64) -> f64 {
        boundary::number(|| add(a, b))
    }

    /// # Safety
    /// Called by Excel with valid arguments.
    unsafe fn xf_hello(name: LPXLOPER12) -> LPXLOPER12 {
        boundary::value(|| {
            // SAFETY: Excel keeps the argument valid during the call.
            let name: String = unsafe { boundary::arg(name) }?;
            Ok(hello(&name))
        })
    }

    fn xf_safediv(a: f64, b: f64) -> LPXLOPER12 {
        boundary::value(|| safe_div(a, b))
    }

    /// # Safety
    /// Called by Excel with valid arguments.
    unsafe fn xf_sum(range: LPXLOPER12) -> LPXLOPER12 {
        boundary::value(|| {
            // SAFETY: Excel keeps the argument valid during the call.
            let range: Vec<Vec<f64>> = unsafe { boundary::arg(range) }?;
            Ok(sum(&range))
        })
    }

    /// # Safety
    /// Called by Excel with valid arguments.
    unsafe fn xf_seq(n: LPXLOPER12) -> LPXLOPER12 {
        boundary::value(|| {
            // SAFETY: Excel keeps the argument valid during the call.
            seq(unsafe { boundary::arg(n) }?)
        })
    }

    /// # Safety
    /// Called by Excel with valid arguments.
    unsafe fn xf_default(x: f64, y: LPXLOPER12) -> LPXLOPER12 {
        boundary::value(|| {
            // SAFETY: Excel keeps the argument valid during the call.
            let y: Option<f64> = unsafe { boundary::arg(y) }?;
            Ok(add_or_default(x, y))
        })
    }

    fn xf_panic() -> LPXLOPER12 {
        boundary::value(|| -> Result<f64, XlError> { panic!("deliberate panic from XF.PANIC") })
    }
}

xllforge::addin! {
    name: "xllforge hello",
    functions: [
        FunctionSpec::new("xf_add", "XF.ADD")
            .type_text("BBB$")
            .args("a,b")
            .category("xllforge")
            .help("Adds two numbers"),
        FunctionSpec::new("xf_hello", "XF.HELLO")
            .type_text("QQ$")
            .args("name")
            .category("xllforge")
            .help("Greets someone by name"),
        FunctionSpec::new("xf_safediv", "XF.SAFEDIV")
            .type_text("QBB$")
            .args("a,b")
            .category("xllforge")
            .help("Divides a by b, or returns #DIV/0!"),
        FunctionSpec::new("xf_sum", "XF.SUM")
            .type_text("QQ$")
            .args("range")
            .category("xllforge")
            .help("Adds up a range of numbers"),
        FunctionSpec::new("xf_seq", "XF.SEQ")
            .type_text("QQ$")
            .args("n")
            .category("xllforge")
            .help("Returns a column with the numbers 1 to n"),
        FunctionSpec::new("xf_default", "XF.DEFAULT")
            .type_text("QBQ$")
            .args("x,[y]")
            .category("xllforge")
            .help("Adds y to x; y is 10 when omitted"),
        FunctionSpec::new("xf_panic", "XF.PANIC")
            .type_text("Q$")
            .category("xllforge")
            .help("Panics on purpose; the cell shows #VALUE!"),
    ],
}

#[cfg(test)]
mod tests {
    use super::*;
    use xllforge::{XlRef, XlValue, XLOPER12};

    fn take(result: LPXLOPER12) -> XlValue {
        // SAFETY: `result` comes from a thunk and is freed once.
        unsafe {
            let value = XlRef::from_ptr(result).to_value();
            xlAutoFree12(result);
            value
        }
    }

    /// Runs `f` with an argument pointer holding `value`.
    fn with_arg(value: impl xllforge::IntoXl, f: impl FnOnce(LPXLOPER12) -> LPXLOPER12) -> XlValue {
        let arg = boundary::value(|| Ok(value));
        let result = take(f(arg));
        take(arg);
        result
    }

    #[test]
    fn thunks_return_expected_values() {
        let text = |s: &str| XlValue::Str(s.into());
        assert_eq!(xf_add(2.0, 3.0), 5.0);
        assert_eq!(take(xf_safediv(6.0, 3.0)), XlValue::Num(2.0));
        assert_eq!(take(xf_safediv(1.0, 0.0)), XlValue::Err(XlError::Div0));
        assert_eq!(take(xf_panic()), XlValue::Err(XlError::Value));

        // SAFETY (all closures): the argument pointer is valid during the call.
        assert_eq!(
            with_arg("Kim", |p| unsafe { xf_hello(p) }),
            text("Hello, Kim!")
        );
        let range = vec![vec![1.0, 2.0], vec![3.0, 4.0]];
        assert_eq!(
            with_arg(range, |p| unsafe { xf_sum(p) }),
            XlValue::Num(10.0)
        );
        assert_eq!(
            with_arg("x", |p| unsafe { xf_sum(p) }),
            XlValue::Err(XlError::Value)
        );
        assert_eq!(
            with_arg(4.0, |p| unsafe { xf_default(1.0, p) }),
            XlValue::Num(5.0)
        );
        assert_eq!(
            with_arg(0.0, |p| unsafe { xf_seq(p) }),
            XlValue::Err(XlError::Num)
        );
        let XlValue::Multi(column) = with_arg(3.0, |p| unsafe { xf_seq(p) }) else {
            panic!("expected an array");
        };
        assert_eq!((column.rows(), column.cols()), (3, 1));
        assert_eq!(column.get(2, 0), Some(&XlValue::Num(3.0)));

        let null: *mut XLOPER12 = std::ptr::null_mut();
        // SAFETY: null reads as a missing argument.
        assert_eq!(take(unsafe { xf_default(1.0, null) }), XlValue::Num(11.0));
    }
}
