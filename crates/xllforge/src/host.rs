//! Boundary module: calls into Excel, and what it says about cells.

use std::fmt;

use xllforge_sys::{self as sys, LPXLOPER12, XLOPER12, XLREF12};

use crate::raw::{OwnedOper, XlRef};
use crate::XlValue;

/// Access to Excel's C API; replaced by a fake in tests.
pub(crate) trait Host {
    /// See [`sys::excel12v`]. The pointers must be valid for the call.
    fn call(&self, xlfn: i32, result: &mut XLOPER12, args: &mut [LPXLOPER12]) -> i32;
}

/// The Excel process this add-in is loaded into.
pub(crate) struct Excel;

impl Host for Excel {
    fn call(&self, xlfn: i32, result: &mut XLOPER12, args: &mut [LPXLOPER12]) -> i32 {
        // SAFETY: the only callers are `call_with` and `async_return` below, which pass
        // live values. The first runs only in exported functions, on the thread on which
        // Excel called them. The second may run on any thread.
        unsafe { sys::excel12v(xlfn, result, args) }
    }
}

/// Calls Excel, reads the result and lets Excel free it.
pub(crate) fn call_with<T>(
    host: &dyn Host,
    xlfn: i32,
    args: &mut [LPXLOPER12],
    read: impl FnOnce(XlRef<'_>) -> T,
) -> Result<T, i32> {
    let mut result = XLOPER12::NIL;
    let status = host.call(xlfn, &mut result, args);
    if status != sys::xlretSuccess {
        return Err(status);
    }
    // SAFETY: Excel reported success, so the result is valid until xlFree.
    let value = read(unsafe { XlRef::from_ptr(&result) });
    // Excel does not mark results it owns. xlFree ignores those without a payload.
    let mut ignored = XLOPER12::NIL;
    host.call(sys::xlFree, &mut ignored, &mut [&mut result]);
    Ok(value)
}

/// Gives Excel the result of an asynchronous function and returns the status. The value
/// stays ours. Excel writes no result, whatever its documentation says, so there is
/// nothing to free; no other callback would be allowed here.
#[cfg(feature = "async")]
pub(crate) fn async_return(host: &dyn Host, handle: &mut XLOPER12, value: &mut OwnedOper) -> i32 {
    let mut ignored = XLOPER12::NIL;
    host.call(
        sys::xlAsyncReturn,
        &mut ignored,
        &mut [handle, value.as_ptr()],
    )
}

/// Whether the user has pressed Esc. Functions that make Excel wait should ask regularly.
#[cfg(feature = "async")]
pub(crate) fn aborted(host: &dyn Host) -> bool {
    call(host, sys::xlAbort, &mut []) == Ok(XlValue::Bool(true))
}

/// Calls Excel with arguments of our own and copies the result.
pub(crate) fn call(host: &dyn Host, xlfn: i32, args: &mut [OwnedOper]) -> Result<XlValue, i32> {
    let mut pointers: Vec<LPXLOPER12> = args.iter_mut().map(OwnedOper::as_ptr).collect();
    call_with(host, xlfn, &mut pointers, |x| x.to_value())
}

/// Cells on one sheet.
#[derive(Clone, Debug, PartialEq, Eq)]
pub(crate) struct Cells {
    /// As Excel writes it: `[Book1]Sheet1`.
    pub sheet: String,
    /// Stays the same when the sheet or workbook gets another name.
    pub sheet_id: Option<sys::IDSHEET>,
    pub areas: Vec<XLREF12>,
}

impl Cells {
    /// The cell or array formula that called the current function. `None` if
    /// it was not called from a cell, or if there is no Excel.
    pub fn caller(host: &dyn Host) -> Option<Self> {
        call_with(host, sys::xlfCaller, &mut [], |caller| {
            Self::of(host, caller)
        })
        .ok()?
    }

    /// The cells of a reference; `None` for any other value.
    pub fn of(host: &dyn Host, reference: XlRef<'_>) -> Option<Self> {
        let areas = reference.areas()?;
        // Excel resolves references without a sheet to the one being calculated.
        let mut oper = reference.oper();
        let sheet = call_with(host, sys::xlSheetNm, &mut [&mut oper], |x| x.to_value());
        let Ok(XlValue::Str(sheet)) = sheet else {
            return None;
        };
        let mut name = OwnedOper::text(&sheet, crate::MAX_STR_UNITS);
        let id = call_with(host, sys::xlSheetId, &mut [name.as_ptr()], |x| x.sheet_id());
        Some(Self {
            sheet,
            sheet_id: id.ok().flatten(),
            areas,
        })
    }

    pub fn same_sheet(&self, other: &Self) -> bool {
        match (self.sheet_id, other.sheet_id) {
            (Some(a), Some(b)) => a == b,
            _ => self.sheet == other.sheet,
        }
    }

    pub fn overlaps(&self, other: &Self) -> bool {
        self.same_sheet(other)
            && self.areas.iter().any(|a| {
                other.areas.iter().any(|b| {
                    a.rwFirst <= b.rwLast
                        && b.rwFirst <= a.rwLast
                        && a.colFirst <= b.colLast
                        && b.colFirst <= a.colLast
                })
            })
    }

    /// The cells that `rows` x `cols` results fill if they spill from here.
    pub fn spilled(&self, rows: usize, cols: usize) -> Self {
        let mut spilled = self.clone();
        // Worksheet dimensions fit, and the sum is far below the limit.
        if let [area] = spilled.areas.as_mut_slice() {
            area.rwLast = area.rwLast.max(area.rwFirst + rows as i32 - 1);
            area.colLast = area.colLast.max(area.colFirst + cols as i32 - 1);
        }
        spilled
    }
}

/// `[Book1]Sheet1!B3`
impl fmt::Display for Cells {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        write!(f, "{}!", self.sheet)?;
        for (i, area) in self.areas.iter().enumerate() {
            let separator = if i > 0 { "," } else { "" };
            let first = column_name(area.colFirst);
            write!(f, "{separator}{first}{}", area.rwFirst + 1)?;
            if (area.rwFirst, area.colFirst) != (area.rwLast, area.colLast) {
                write!(f, ":{}{}", column_name(area.colLast), area.rwLast + 1)?;
            }
        }
        Ok(())
    }
}

/// `A` for 0, `XFD` for 16383.
fn column_name(column: i32) -> String {
    let mut letters = Vec::new();
    let mut n = column.max(0) as u32 + 1;
    while n > 0 {
        n -= 1;
        letters.push(char::from(b'A' + (n % 26) as u8));
        n /= 26;
    }
    letters.iter().rev().collect()
}

#[cfg(test)]
pub(crate) mod tests {
    use super::*;

    pub fn cells(sheet: &str, id: usize, [r1, r2, c1, c2]: [i32; 4]) -> Cells {
        Cells {
            sheet: sheet.into(),
            sheet_id: Some(id),
            areas: vec![XLREF12 {
                rwFirst: r1,
                rwLast: r2,
                colFirst: c1,
                colLast: c2,
            }],
        }
    }

    /// Answers like Excel for a formula in B3 of a sheet.
    struct Sheet;

    impl Host for Sheet {
        fn call(&self, xlfn: i32, result: &mut XLOPER12, args: &mut [LPXLOPER12]) -> i32 {
            match xlfn {
                sys::xlfCaller => {
                    let r#ref = cells("", 0, [2, 2, 1, 1]).areas[0];
                    let sref = sys::XLOPER12SRef { count: 1, r#ref };
                    result.val.sref = sref;
                    result.xltype = sys::xltypeSRef;
                }
                sys::xlSheetNm => {
                    static NAME: [u16; 4] = [3, b'[' as u16, b'x' as u16, b']' as u16];
                    result.val.str = NAME.as_ptr().cast_mut();
                    result.xltype = sys::xltypeStr;
                }
                sys::xlSheetId => {
                    // SAFETY: the caller passes one live value.
                    let name = unsafe { XlRef::from_ptr(args[0]) }.to_value();
                    assert_eq!(name, XlValue::Str("[x]".into()));
                    result.val.mref = sys::XLOPER12MRef {
                        lpmref: std::ptr::null_mut(),
                        idSheet: 77,
                    };
                    result.xltype = sys::xltypeRef;
                }
                _ => {}
            }
            sys::xlretSuccess
        }
    }

    #[test]
    fn caller_has_sheet_and_id() {
        let caller = Cells::caller(&Sheet).unwrap();
        assert_eq!(caller, cells("[x]", 77, [2, 2, 1, 1]));
        assert_eq!(caller.to_string(), "[x]!B3");
    }

    #[test]
    fn overlap_uses_the_id_not_the_name() {
        let a = cells("[Book1]S", 1, [0, 4, 0, 0]);
        assert!(a.overlaps(&cells("[Saved.xlsx]S", 1, [4, 9, 0, 3])));
        assert!(!a.overlaps(&cells("[Book1]S", 2, [4, 9, 0, 3])));
        assert!(!a.overlaps(&cells("[Book1]S", 1, [5, 9, 0, 3])));
        assert!(!a.overlaps(&cells("[Book1]S", 1, [0, 4, 1, 1])));
        let mut unknown = a.clone();
        unknown.sheet_id = None;
        assert!(a.overlaps(&unknown));
    }

    #[test]
    fn addresses() {
        let mut two = cells("S", 1, [0, 1, 26, 27]);
        two.areas
            .push(cells("", 0, [1_048_575, 1_048_575, 16_383, 16_383]).areas[0]);
        assert_eq!(two.to_string(), "S!AA1:AB2,XFD1048576");
        let spilled = cells("S", 1, [2, 2, 1, 1]).spilled(3, 2);
        assert_eq!(spilled.to_string(), "S!B3:C5");
        assert_eq!(column_name(25), "Z");
        assert_eq!(column_name(701), "ZZ");
        assert_eq!(column_name(702), "AAA");
    }
}
