//! The worksheet functions that `diagnostics` in `addin!` adds.
//!
//! Both are volatile: nothing else tells Excel that the log has changed. They use
//! [`boundary::value`], which does not record, so they never fill the log themselves.

use xllforge_sys::{self as sys, LPXLOPER12};

use crate::boundary::value;
use crate::host::{call_with, Cells, Excel, Host};
use crate::raw::{XlRef, XlView};
use crate::{errors, FromXl, FunctionSpec, XlArray, XlError, XlValue};

/// Rows of `ERRORS()` without an argument.
const DEFAULT_ROWS: i32 = 20;

/// Whether `<prefix>.LASTERROR` is a valid worksheet name.
pub const fn is_valid_prefix(prefix: &str) -> bool {
    let bytes = prefix.as_bytes();
    let mut i = 0;
    while i < bytes.len() {
        let letter = bytes[i].is_ascii_alphabetic() || bytes[i] == b'_' || bytes[i] >= 0x80;
        if !letter && (i == 0 || !(bytes[i].is_ascii_digit() || bytes[i] == b'.')) {
            return false;
        }
        i += 1;
    }
    !bytes.is_empty() && bytes.len() <= 100
}

pub fn specs(prefix: &str, category: &'static str) -> [FunctionSpec; 2] {
    let spec = |procedure: &'static str, name: &str| {
        FunctionSpec::new(procedure, format!("{prefix}.{name}")).category(category)
    };
    [
        // U instead of Q: the function gets the reference, not the values.
        spec("xllforge_last_error", "LASTERROR")
            .type_text("QU")
            .volatile()
            .args("[cell]")
            .help("Explains the latest error of this add-in, or the one in a cell")
            .arg_help("Cell or range with an error; if omitted, the latest error anywhere"),
        spec("xllforge_errors", "ERRORS")
            .type_text("QQ")
            .volatile()
            .args("[count]")
            .help("Lists the latest errors of this add-in: time, function, cell, error, message")
            .arg_help("Number of rows, 20 if omitted"),
    ]
}

/// # Safety
///
/// `cell` must be null or an argument that Excel passed to the current call.
pub unsafe fn last_error(cell: LPXLOPER12) -> LPXLOPER12 {
    // SAFETY: Excel keeps arguments valid and unchanged during the call.
    value(|| last_error_in(&Excel, unsafe { XlRef::from_ptr(cell) }))
}

fn last_error_in(host: &dyn Host, cell: XlRef<'_>) -> Result<String, XlError> {
    let record = match cell.view() {
        XlView::Missing => errors::recent(1).pop(),
        // Not xlCoerce for anything but references: it crashes on a missing value.
        _ if cell.areas().is_some() => {
            let mut oper = cell.oper();
            match call_with(host, sys::xlCoerce, &mut [&mut oper], has_error) {
                // The cell was repaired; an old message would mislead.
                Ok(false) => None,
                Ok(true) => Cells::of(host, cell).and_then(|cells| errors::latest_in(&cells)),
                // The cell is not calculated yet. Excel ignores this result, calculates
                // the cell and calls again.
                Err(_) => return Err(XlError::NA),
            }
        }
        XlView::Err(e) => return Err(e),
        _ => return Err(XlError::Value),
    };
    Ok(record.map_or(String::new(), |r| r.to_string()))
}

fn has_error(values: XlRef<'_>) -> bool {
    let is_error = |cell: XlRef<'_>| matches!(cell.view(), XlView::Err(_));
    match values.view() {
        XlView::Multi(cells) => cells.iter().any(is_error),
        _ => is_error(values),
    }
}

/// # Safety
///
/// `count` must be null or an argument that Excel passed to the current call.
pub unsafe fn errors(count: LPXLOPER12) -> LPXLOPER12 {
    // SAFETY: Excel keeps arguments valid and unchanged during the call.
    value(|| table(Option::from_xl(unsafe { XlRef::from_ptr(count) })?))
}

/// Always has the requested number of rows, so that the spilled range does not change
/// its size when an error is added.
fn table(count: Option<i32>) -> Result<XlArray, XlError> {
    let rows = match usize::try_from(count.unwrap_or(DEFAULT_ROWS)) {
        Ok(rows @ 1..) => rows.min(errors::capacity().max(1)),
        _ => return Err(XlError::Num),
    };
    let mut cells = Vec::with_capacity(rows * 5);
    for record in errors::recent(rows) {
        let time = sys::format_local_time(record.time);
        let cell = record.cell.unwrap_or_default();
        let error = record.error.to_string();
        let texts = [time, record.function.into(), cell, error, record.message];
        cells.extend(texts.map(XlValue::Str));
    }
    cells.resize(rows * 5, XlValue::Str(String::new()));
    XlArray::new(rows, 5, cells)
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::errors::tests::exclusive;
    use crate::raw::OwnedOper;
    use crate::XlFailure;
    use xllforge_sys::XLOPER12;

    #[test]
    fn prefixes() {
        for ok in ["XF", "_x", "A.B1", "합"] {
            assert!(is_valid_prefix(ok), "{ok}");
        }
        for bad in ["", "1A", ".A", "A B", "A-B"] {
            assert!(!is_valid_prefix(bad), "{bad}");
        }
    }

    #[test]
    fn table_has_a_fixed_size() {
        let _alone = exclusive();
        errors::record("D.TABLE", XlFailure::new(XlError::Div0, "why"), (1, 1));
        let array = table(Some(3)).unwrap();
        assert_eq!((array.rows(), array.cols()), (3, 5));
        assert_eq!(array.get(2, 4), Some(&XlValue::Str(String::new())));
        assert_eq!(table(None).unwrap().rows(), 20);
        assert_eq!(
            table(Some(i32::MAX)).unwrap().rows(),
            errors::DEFAULT_CAPACITY
        );
        assert_eq!(table(Some(0)), Err(XlError::Num));
        assert_eq!(table(Some(-1)), Err(XlError::Num));
    }

    /// xlCoerce returns `status` and `value`.
    struct Coerce(i32, XLOPER12);

    impl Host for Coerce {
        fn call(&self, xlfn: i32, result: &mut XLOPER12, _: &mut [LPXLOPER12]) -> i32 {
            if xlfn != sys::xlCoerce {
                return sys::xlretFailed;
            }
            *result = self.1;
            self.0
        }
    }

    #[test]
    fn last_error_of_values_and_uncalculated_cells() {
        let mut num = OwnedOper::new(&XlValue::Num(1.0));
        // SAFETY: `num` is live.
        let one = unsafe { *num.as_ptr() };
        let ask = |status, value: XlValue| {
            last_error_in(&Coerce(status, one), OwnedOper::new(&value).borrow())
        };
        assert_eq!(ask(0, XlValue::Num(5.0)), Err(XlError::Value));
        assert_eq!(ask(0, XlValue::Err(XlError::Ref)), Err(XlError::Ref));

        let mut cell = XLOPER12::NIL;
        cell.xltype = sys::xltypeSRef;
        cell.val.sref = sys::XLOPER12SRef {
            count: 1,
            r#ref: crate::host::tests::cells("", 0, [0; 4]).areas[0],
        };
        // SAFETY: `cell` is a live single reference.
        let cell = unsafe { XlRef::from_ptr(&cell) };
        let ask = |status| last_error_in(&Coerce(status, one), cell);
        assert_eq!(ask(sys::xlretUncalced), Err(XlError::NA));
        assert_eq!(ask(sys::xlretSuccess), Ok(String::new()));
    }
}
