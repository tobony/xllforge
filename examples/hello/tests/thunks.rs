//! Calls the generated thunks like Excel does. This needs `unsafe`, which the
//! add-in forbids, so the add-in is included here as a module.

#[path = "../src/lib.rs"]
mod hello;

use hello::*;
use xllforge::{boundary, IntoXl, XlError, XlRef, XlValue, LPXLOPER12};

fn take(result: LPXLOPER12) -> XlValue {
    // SAFETY: `result` comes from a thunk and is freed once.
    unsafe {
        let value = XlRef::from_ptr(result).to_value();
        xlAutoFree12(result);
        value
    }
}

/// Runs `f` with argument pointers holding `values`.
fn call<const N: usize>(
    values: [XlValue; N],
    f: impl FnOnce([LPXLOPER12; N]) -> LPXLOPER12,
) -> XlValue {
    let args = values.map(|value| boundary::value(|| Ok(value)));
    let result = take(f(args));
    for arg in args {
        take(arg);
    }
    result
}

#[test]
fn thunks_return_expected_values() {
    let num = XlValue::Num;
    let text = |s: &str| XlValue::Str(s.into());
    // SAFETY (all closures): the argument pointers are valid during the call.
    let hello = |v| call([v], |[p]| unsafe { xf_hello(p) });
    let safediv = |a, b| call([num(a), num(b)], |[a, b]| unsafe { xf_safediv(a, b) });
    let sum = |v| call([v], |[p]| unsafe { xf_sum(p) });
    let seq = |n| call([num(n)], |[p]| unsafe { xf_seq(p) });
    let default = |x, y| call([num(x), y], |[x, y]| unsafe { xf_default(x, y) });

    assert_eq!(xf_add(2.0, 3.0), 5.0);
    assert_eq!(hello(text("Rust")), text("Hello, Rust!"));
    assert_eq!(safediv(6.0, 3.0), num(2.0));
    assert_eq!(safediv(1.0, 0.0), XlValue::Err(XlError::Div0));
    assert_eq!(
        sum(vec![vec![1.0, 2.0], vec![3.0, 4.0]].into_xl()),
        num(10.0)
    );
    assert_eq!(sum(text("x")), XlValue::Err(XlError::Value));
    assert_eq!(seq(3.0), vec![1.0, 2.0, 3.0].into_xl());
    assert_eq!(seq(0.0), XlValue::Err(XlError::Num));
    assert_eq!(default(5.0, num(2.0)), num(7.0));
    assert_eq!(take(xf_panic()), XlValue::Err(XlError::Value));

    // A null pointer reads as a missing argument.
    let null = std::ptr::null_mut();
    let omitted = call([num(5.0)], |[x]| unsafe { xf_default(x, null) });
    assert_eq!(omitted, num(15.0));
}
