//! Calls a worksheet function through a raw address, by type text.

use crate::abi::{Fp12, Xloper12};
use std::ffi::c_void;

#[derive(Clone, Copy, Debug, PartialEq)]
pub enum Kind {
    /// `f64` by value.
    B,
    /// Pointer to an XLOPER12.
    Q,
    /// Like `Q`, but references arrive as references.
    U,
    /// `K%`, pointer to an FP12.
    K,
    /// Pointer to the handle of an asynchronous call.
    X,
    /// `>` in place of the result of an asynchronous function.
    Nothing,
}

/// One argument. All pointers are passed the same way, whatever they point to.
pub enum Slot {
    B(f64),
    P(*mut c_void),
}

#[derive(Debug, PartialEq)]
pub enum Returned {
    B(f64),
    Q(*mut Xloper12),
    K(*mut Fp12),
    Nothing,
}

/// Splits a type text such as `QBQ$` into its return kind and argument kinds.
pub fn parse_type_text(text: &str) -> Result<(Kind, Vec<Kind>), String> {
    // Trailing modifiers: volatile, thread-safe, macro-sheet, cluster-safe.
    let core = text.trim_end_matches(['!', '$', '#', '&']);
    let (mut kinds, core) = match core.strip_prefix('>') {
        Some(arguments) => (vec![Kind::Nothing], arguments),
        None => (Vec::new(), core),
    };
    let is_async = !kinds.is_empty();
    let mut chars = core.chars().peekable();
    while let Some(c) = chars.next() {
        let large = chars.next_if_eq(&'%').is_some();
        kinds.push(match (c, large) {
            ('B', false) => Kind::B,
            ('Q', false) => Kind::Q,
            ('U', false) if !kinds.is_empty() => Kind::U,
            ('K', true) => Kind::K,
            ('X', false) if is_async && !kinds.contains(&Kind::X) => Kind::X,
            _ => {
                let percent = if large { "%" } else { "" };
                return Err(format!(
                    "unsupported type \"{c}{percent}\" in type text {text:?}"
                ));
            }
        });
    }
    if kinds.is_empty() {
        return Err(format!("no return type in type text {text:?}"));
    }
    // Excel also uses `>` for functions that change their argument.
    if is_async && !kinds.contains(&Kind::X) {
        return Err(format!("no X argument in type text {text:?}"));
    }
    let ret = kinds.remove(0);
    if kinds.len() > 4 {
        return Err(format!("more than 4 arguments in type text {text:?}"));
    }
    Ok((ret, kinds))
}

/// Expands to nested matches that peel one slot at a time. Each leaf transmutes
/// the address to the exact function type for the slots matched so far, which
/// covers all 2^n argument combinations for n = 0..=4.
macro_rules! dispatch {
    (@call $f:ident, $ret:ty, $($v:ident: $t:ty),*) => {{
        // SAFETY: the caller of `call` guarantees that the function at this
        // address has exactly this signature.
        let f = unsafe {
            std::mem::transmute::<*const c_void, unsafe extern "system" fn($($t),*) -> $ret>($f)
        };
        // SAFETY: as above; the pointer arguments are valid for the call.
        Some(unsafe { f($(*$v),*) })
    }};
    ($f:ident, $ret:ty, $slots:expr, ($($v:ident: $t:ty),*), ()) => {
        match $slots {
            [] => dispatch!(@call $f, $ret, $($v: $t),*),
            _ => None,
        }
    };
    ($f:ident, $ret:ty, $slots:expr, ($($v:ident: $t:ty),*), ($next:ident $($more:ident)*)) => {
        match $slots {
            [] => dispatch!(@call $f, $ret, $($v: $t),*),
            [Slot::B($next), rest @ ..] =>
                dispatch!($f, $ret, rest, ($($v: $t,)* $next: f64), ($($more)*)),
            [Slot::P($next), rest @ ..] =>
                dispatch!($f, $ret, rest, ($($v: $t,)* $next: *mut c_void), ($($more)*)),
        }
    };
}

/// Calls `f`; returns `None` when there are more than 4 arguments.
///
/// # Safety
/// `f` must be the address of an `extern "system"` function that takes exactly
/// the given slots and returns `ret`, and the pointers must be valid for it.
pub unsafe fn call(f: *const c_void, ret: Kind, slots: &[Slot]) -> Option<Returned> {
    match ret {
        Kind::B => dispatch!(f, f64, slots, (), (a b c d)).map(Returned::B),
        Kind::Q | Kind::U => dispatch!(f, *mut Xloper12, slots, (), (a b c d)).map(Returned::Q),
        Kind::K => dispatch!(f, *mut Fp12, slots, (), (a b c d)).map(Returned::K),
        Kind::X | Kind::Nothing => {
            dispatch!(f, (), slots, (), (a b c d)).map(|()| Returned::Nothing)
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::abi::{XlVal, XLTYPE_NUM};

    #[test]
    fn type_text() {
        use Kind::{Nothing, B, K, Q, U, X};
        assert_eq!(parse_type_text("BBB$"), Ok((B, vec![B, B])));
        assert_eq!(parse_type_text("Q"), Ok((Q, vec![])));
        assert_eq!(parse_type_text("QQBQB!#"), Ok((Q, vec![Q, B, Q, B])));
        assert_eq!(parse_type_text("K%K%B$"), Ok((K, vec![K, B])));
        assert_eq!(parse_type_text("BK%QK%"), Ok((B, vec![K, Q, K])));
        assert_eq!(parse_type_text("QUB!"), Ok((Q, vec![U, B])));
        assert_eq!(parse_type_text(">QBX$"), Ok((Nothing, vec![Q, B, X])));
        assert_eq!(parse_type_text(">XQ$!"), Ok((Nothing, vec![X, Q])));
        for bad in [
            ">", ">Q", "QX", ">XX", "Q>X", "", "$", "U", "BJ", "QBBBBB", "1Q", "K", "BK", "Q%",
            "%K",
        ] {
            assert!(parse_type_text(bad).is_err(), "{bad}");
        }
    }

    trait Digit {
        fn digit(self) -> f64;
    }
    impl Digit for f64 {
        fn digit(self) -> f64 {
            self
        }
    }
    impl Digit for *mut Xloper12 {
        fn digit(self) -> f64 {
            // SAFETY: the test passes pointers to live numeric XLOPER12s.
            unsafe { (*self).val.num }
        }
    }

    /// Generates a callee for every signature and checks that each argument
    /// arrives in its own position.
    macro_rules! check_all {
        ($n:ident, ($($v:ident: $t:ty = $k:ident),*), ($($more:ident)*)) => {
            check_all!(@one $n, ($($v: $t = $k),*));
            check_all!(@next $n, ($($v: $t = $k),*), ($($more)*));
        };
        (@next $n:ident, ($($done:tt)*), ()) => {};
        (@next $n:ident, (), ($next:ident $($more:ident)*)) => {
            check_all!($n, ($next: f64 = B), ($($more)*));
            check_all!($n, ($next: *mut Xloper12 = Q), ($($more)*));
        };
        (@next $n:ident, ($($v:ident: $t:ty = $k:ident),+), ($next:ident $($more:ident)*)) => {
            check_all!($n, ($($v: $t = $k,)+ $next: f64 = B), ($($more)*));
            check_all!($n, ($($v: $t = $k,)+ $next: *mut Xloper12 = Q), ($($more)*));
        };
        (@one $n:ident, ($($v:ident: $t:ty = $k:ident),*)) => {{
            extern "system" fn ret_b($($v: $t),*) -> f64 {
                #[allow(unused_mut)]
                let mut acc = 0.0;
                $(acc = acc * 10.0 + $v.digit();)*
                acc
            }
            extern "system" fn ret_q($($v: $t),*) -> *mut Xloper12 {
                let num = ret_b($($v),*);
                Box::into_raw(Box::new(Xloper12 { val: XlVal { num }, xltype: XLTYPE_NUM }))
            }
            let kinds: &[Kind] = &[$(Kind::$k),*];
            let mut opers: Vec<Xloper12> = (1..=kinds.len())
                .map(|i| Xloper12 { val: XlVal { num: i as f64 }, xltype: XLTYPE_NUM })
                .collect();
            let slots: Vec<Slot> = kinds.iter().zip(&mut opers).enumerate()
                .map(|(i, (k, op))| match k {
                    Kind::B => Slot::B((i + 1) as f64),
                    _ => Slot::P(std::ptr::from_mut(op).cast()),
                })
                .collect();
            let want = [0.0, 1.0, 12.0, 123.0, 1234.0][kinds.len()];
            // SAFETY: the callees were generated from the same kinds.
            let (b, q) = unsafe {
                (call(ret_b as *const c_void, Kind::B, &slots),
                 call(ret_q as *const c_void, Kind::Q, &slots))
            };
            assert_eq!(b, Some(Returned::B(want)), "{kinds:?}");
            let Some(Returned::Q(p)) = q else { panic!("{kinds:?}") };
            // SAFETY: `ret_q` returned a leaked Box.
            assert_eq!(unsafe { Box::from_raw(p) }.digit_ref(), want, "{kinds:?}");
            $n += 2;
        }};
    }

    impl Xloper12 {
        fn digit_ref(&self) -> f64 {
            // SAFETY: only used on numeric XLOPER12s.
            unsafe { self.val.num }
        }
    }

    #[test]
    fn every_signature_passes_arguments_in_order() {
        let mut checked = 0;
        check_all!(checked, (), (a b c d));
        assert_eq!(checked, 2 * (1 + 2 + 4 + 8 + 16));
    }

    #[test]
    fn five_arguments_are_refused() {
        let slots = [1.0, 2.0, 3.0, 4.0, 5.0].map(Slot::B);
        // SAFETY: with 5 slots the address is never called.
        assert_eq!(unsafe { call(std::ptr::null(), Kind::B, &slots) }, None);
    }
}
