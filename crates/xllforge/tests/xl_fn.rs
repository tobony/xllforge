//! `#[xl_fn]` in an add-in that contains no unsafe code.
#![cfg(feature = "macros")]

use xllforge::{boundary, FunctionSpec, IntoXl, XlError, XlFunction, XlRef, XlValue, LPXLOPER12};

#[forbid(unsafe_code)]
#[deny(warnings)]
mod user_addin {
    use xllforge::xl_fn;

    pub mod math {
        use xllforge::{xl_fn, XlError, XlValue};

        /// A parameter may have the name of the function.
        #[xl_fn(args(r#type = "Kind"))]
        pub fn scale(scale: f64, r#type: i32) -> Result<f64, XlError> {
            Ok(scale * f64::from(r#type))
        }

        #[xl_fn(export = "KindOf")]
        pub fn kind(value: XlValue) -> &'static str {
            match value {
                XlValue::Num(_) => "number",
                _ => "other",
            }
        }

        type Price = f64;

        #[xl_fn]
        pub fn alias(mut price: Price) -> Price {
            price += 1.0;
            price
        }
    }

    #[xl_fn(name = "더하기")]
    pub fn add_korean(a: f64, b: f64) -> f64 {
        a + b
    }

    #[xl_fn]
    pub fn boom(x: f64) -> f64 {
        panic!("{x}")
    }

    #[cfg(any())]
    #[xl_fn]
    fn left_out_above() -> f64 {
        undefined()
    }

    #[xl_fn]
    #[cfg(any())]
    fn left_out_below() -> f64 {
        undefined()
    }

    xllforge::addin! {
        name: "macro add-in",
        functions: [math::scale, self::math::kind, math::alias, add_korean, boom],
    }
}

use user_addin::math::{alias, kind, scale};
use user_addin::{add_korean, boom};

fn take(oper: LPXLOPER12) -> XlValue {
    // SAFETY: each result is read and freed once.
    unsafe {
        let value = XlRef::from_ptr(oper).to_value();
        user_addin::xlAutoFree12(oper);
        value
    }
}

#[test]
fn specifications() {
    assert_eq!(
        <scale as XlFunction>::spec(),
        FunctionSpec::new("xf_scale", "SCALE")
            .type_text("QQQ")
            .args("scale,type")
            .arg_help("")
            .arg_help("Kind")
    );
    assert_eq!(
        <kind as XlFunction>::spec(),
        FunctionSpec::new("KindOf", "KIND")
            .type_text("QQ")
            .args("value")
    );
    // An alias of f64 is not recognised, but works.
    assert_eq!(
        <alias as XlFunction>::spec(),
        FunctionSpec::new("xf_alias", "ALIAS")
            .type_text("QQ")
            .args("price")
    );
    assert_eq!(
        <add_korean as XlFunction>::spec(),
        FunctionSpec::new("xf_ub354ud558uae30", "더하기")
            .type_text("BBB")
            .args("a,b")
    );
    assert_eq!(
        <boom as XlFunction>::spec(),
        FunctionSpec::new("xf_boom", "BOOM")
            .type_text("BB")
            .args("x")
    );
}

#[test]
fn thunks() {
    use user_addin::math::{xf_alias, xf_scale, KindOf};

    let oper = |v: XlValue| boundary::value(|| Ok(v));
    let (two, three) = (oper(2.0.into_xl()), oper(3.0.into_xl()));
    let bad = oper(XlValue::Err(XlError::NA));
    // SAFETY: the arguments stay valid until they are freed below.
    unsafe {
        assert_eq!(take(xf_scale(two, three)), XlValue::Num(6.0));
        assert_eq!(take(xf_scale(two, bad)), XlValue::Err(XlError::NA));
        assert_eq!(take(KindOf(two)), XlValue::Str("number".into()));
        assert_eq!(take(xf_alias(two)), XlValue::Num(3.0));
    }
    for argument in [two, three, bad] {
        take(argument);
    }
    assert_eq!(user_addin::xf_ub354ud558uae30(2.0, 3.0), 5.0);
    assert!(user_addin::xf_boom(1.0).is_nan());
}
