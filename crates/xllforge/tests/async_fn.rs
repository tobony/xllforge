//! `#[xl_fn(async)]` in an add-in that contains no unsafe code. Running such functions
//! needs a host; see tools/mock-host and tests/excel-async.
#![cfg(all(feature = "macros", feature = "async"))]

use xllforge::{FunctionSpec, XlFunction};

#[forbid(unsafe_code)]
#[deny(warnings)]
mod user_addin {
    use std::time::Duration;

    use xllforge::{xl_fn, CancelToken, XlError, XlFailure, XlMatrix, XlValue};

    #[xl_fn(name = "T.SLOW", async, args(b = "Second"))]
    pub fn slow(a: f64, cancel: CancelToken, mut b: Option<f64>) -> Result<f64, XlFailure> {
        if cancel.wait(Duration::from_millis(1)) {
            Err(XlError::NA)?;
        }
        b.get_or_insert(1.0);
        Ok(a + b.unwrap_or_default())
    }

    /// Every kind of result, and a parameter with the name of the function.
    #[xl_fn(async, volatile)]
    pub fn text(text: String) -> &'static str {
        match text.is_empty() {
            true => "empty",
            false => "text",
        }
    }

    #[xl_fn(async, thread_safe)]
    pub fn block(m: XlMatrix, _any: XlValue) -> XlMatrix {
        m
    }

    #[xl_fn(async)]
    pub fn nothing() -> bool {
        true
    }

    xllforge::addin! {
        name: "async add-in",
        functions: [
            slow, text, block, nothing,
            #[cfg(any())]
            left_out,
        ],
        async_workers: 4,
        async_queue: 1000,
    }
}

#[test]
fn specifications() {
    let types =
        |spec: FunctionSpec, text: &'static str| assert_eq!(spec.clone().type_text(text), spec);
    types(<user_addin::text as XlFunction>::spec(), ">QX$!");
    types(<user_addin::block as XlFunction>::spec(), ">QQX$");
    types(<user_addin::nothing as XlFunction>::spec(), ">X$");
    assert_eq!(
        <user_addin::slow as XlFunction>::spec(),
        FunctionSpec::new("xf_t_slow", "T.SLOW")
            .type_text(">QQX$")
            .args("a,[b]")
            .arg_help("")
            .arg_help("Second")
    );
}

#[test]
fn calls_without_a_handle_are_ignored() {
    // Without Excel there is nobody to answer, so the function does not run.
    let null = std::ptr::null_mut();
    // SAFETY: null arguments are allowed.
    unsafe {
        user_addin::xf_t_slow(null, null, null);
        user_addin::xf_nothing(null);
    }
    user_addin::xllforge_calculation_canceled();
    user_addin::xllforge_calculation_ended();
    assert_eq!(user_addin::xlAutoClose(), 1);
}
