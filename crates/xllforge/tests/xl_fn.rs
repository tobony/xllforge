//! `#[xl_fn]` in an add-in that contains no unsafe code.
#![cfg(feature = "macros")]

use xllforge::{
    boundary, FunctionSpec, IntoXl, XlArray, XlError, XlFunction, XlMatrix, XlRef, XlValue,
    LPXLOPER12,
};

#[forbid(unsafe_code)]
#[deny(warnings)]
mod user_addin {
    use xllforge::{xl_fn, XlError, XlMatrix};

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

    #[xl_fn]
    pub fn transpose(m: XlMatrix) -> xllforge::XlMatrix {
        XlMatrix::from_fn(m.cols(), m.rows(), |r, c| m[(c, r)]).expect("valid dimensions")
    }

    #[xl_fn]
    pub fn total(m: XlMatrix, factor: f64) -> f64 {
        m.values().iter().sum::<f64>() * factor
    }

    #[xl_fn]
    pub fn labelled(m: XlMatrix, label: String) -> Result<XlMatrix, XlError> {
        if label.is_empty() {
            return Err(XlError::NA);
        }
        Ok(m.map(|x| x + 1.0))
    }

    #[xl_fn(broadcast)]
    pub fn root(x: f64) -> Result<f64, XlError> {
        if x < 0.0 {
            return Err(XlError::Num);
        }
        Ok(x.sqrt())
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
        functions: [
            math::scale, self::math::kind, math::alias, add_korean, boom,
            transpose, total, labelled, root,
        ],
    }
}

use user_addin::math::{alias, kind, scale};
use user_addin::{add_korean, boom, labelled, root, total, transpose};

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
fn matrix_functions() {
    use user_addin::{xf_labelled, xf_root, xf_total, xf_transpose};

    let types =
        |spec: FunctionSpec, text: &'static str| assert_eq!(spec.clone().type_text(text), spec);
    types(<transpose as XlFunction>::spec(), "K%K%");
    types(<total as XlFunction>::spec(), "BK%B");
    types(<labelled as XlFunction>::spec(), "QQQ");
    types(<root as XlFunction>::spec(), "QQ");

    let input = XlMatrix::new(2, 2, vec![1.0, 2.0, 3.0, 4.0]).unwrap();
    let block = boundary::matrix(|| Ok(input.clone()));
    let oper = |v: XlValue| boundary::value(|| Ok(v));
    let (cells, text, none) = (
        oper(input.into_xl()),
        oper("x".into_xl()),
        oper("".into_xl()),
    );
    let list = |v: Vec<f64>| v.into_iter().map(XlValue::Num).collect();
    let square = |v| XlArray::new(2, 2, list(v)).into_xl();
    // SAFETY: the arguments stay valid until they are freed below; `block` is used
    // before and while the next matrix is made, not after.
    unsafe {
        assert_eq!(xf_total(block, 2.0), 20.0);
        let turned = boundary::matrix_arg(xf_transpose(block)).unwrap();
        assert_eq!(turned.values(), [1.0, 3.0, 2.0, 4.0]);
        assert_eq!(
            take(xf_labelled(cells, text)),
            square(vec![2.0, 3.0, 4.0, 5.0])
        );
        assert_eq!(take(xf_labelled(cells, none)), XlValue::Err(XlError::NA));
        assert_eq!(take(xf_labelled(text, text)), XlValue::Err(XlError::Value));
        let roots = [1.0, 2.0, 3.0, 4.0].map(f64::sqrt);
        assert_eq!(take(xf_root(cells)), square(roots.into()));
        // An invalid block gives the errors that Excel shows as #NUM!.
        assert!(xf_total(std::ptr::null(), 1.0).is_nan());
        assert!(xf_transpose(std::ptr::null()).is_null());
    }
    for argument in [cells, text, none] {
        take(argument);
    }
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
