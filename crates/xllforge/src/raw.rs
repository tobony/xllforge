//! Boundary module: reading, allocating and freeing `XLOPER12` values.
//!
//! Ownership rule: a payload is allocated only by [`encode`] and
//! [`numbers_into_dll_owned`], and released only by [`free_payload`]. Strings are `Box<[u16]>`, cells are `Box<[XLOPER12]>` and a
//! returned root is `Box<XLOPER12>`, all from the Rust global allocator.
//!
//! The exception is a result without a payload: [`into_result`] writes it to memory of the
//! current thread, and nobody frees it.

use std::cell::Cell;
use std::marker::PhantomData;
use std::ptr;

use xllforge_sys::{self as sys, XLOPER12Array, XLOPER12Val, LPXLOPER12, XLOPER12, XLREF12};

use crate::matrix::{cell_count, reserve};
use crate::{XlArray, XlError, XlValue};

/// Longest string Excel accepts, in UTF-16 code units.
pub const MAX_STR_UNITS: usize = 32_767;

/// A borrowed `XLOPER12` whose payload is known to be readable.
///
/// Holds a copy of the 32-byte root, not a reference: 32-bit callers do not
/// guarantee the 8-byte alignment that a `&XLOPER12` would require.
#[derive(Clone, Copy)]
pub struct XlRef<'a> {
    oper: XLOPER12,
    payload: PhantomData<&'a XLOPER12>,
}

/// The content of an [`XlRef`].
#[derive(Clone, Copy)]
pub enum XlView<'a> {
    Num(f64),
    /// UTF-16 code units, without the length prefix.
    Str(&'a [u16]),
    Bool(bool),
    Err(XlError),
    Int(i32),
    Missing,
    Nil,
    Multi(XlCells<'a>),
}

/// The cells of a borrowed array, in row-major order.
#[derive(Clone, Copy)]
pub struct XlCells<'a> {
    first: *const XLOPER12,
    rows: usize,
    cols: usize,
    payload: PhantomData<&'a XLOPER12>,
}

impl<'a> XlRef<'a> {
    /// Wraps a pointer received from Excel. Null reads as a missing argument.
    ///
    /// # Safety
    ///
    /// A non-null `oper` must be readable (any alignment), hold a valid value,
    /// and its payload must stay valid and unchanged for `'a`.
    pub unsafe fn from_ptr(oper: *const XLOPER12) -> Self {
        let oper = if oper.is_null() {
            scalar(sys::xltypeMissing, XLOPER12Val { w: 0 })
        } else {
            // SAFETY: non-null and readable per the contract.
            unsafe { oper.read_unaligned() }
        };
        Self {
            oper,
            payload: PhantomData,
        }
    }

    /// Decodes the value. References, which type `Q` arguments never carry, and
    /// malformed values read as `#VALUE!`.
    pub fn view(self) -> XlView<'a> {
        let val = self.oper.val;
        // SAFETY (all blocks below): `from_ptr` requires a valid value, so the
        // union arm named by the type is initialised and its payload readable.
        match self.oper.base_type() {
            // SAFETY: see above.
            sys::xltypeNum => XlView::Num(unsafe { val.num }),
            sys::xltypeStr => {
                // SAFETY: see above.
                let text = unsafe { val.str };
                if text.is_null() {
                    return XlView::Str(&[]);
                }
                // SAFETY: a counted string holds its length, then that many units.
                XlView::Str(unsafe { std::slice::from_raw_parts(text.add(1), usize::from(*text)) })
            }
            // SAFETY: see above.
            sys::xltypeBool => XlView::Bool(unsafe { val.xbool } != 0),
            // SAFETY: see above.
            sys::xltypeErr => XlView::Err(XlError::from_code(unsafe { val.err })),
            // SAFETY: see above.
            sys::xltypeInt => XlView::Int(unsafe { val.w }),
            sys::xltypeMissing => XlView::Missing,
            sys::xltypeNil => XlView::Nil,
            sys::xltypeMulti => {
                // SAFETY: see above.
                let array = unsafe { val.array };
                match (usize::try_from(array.rows), usize::try_from(array.columns)) {
                    (Ok(rows), Ok(cols))
                        if !array.lparray.is_null() && rows.checked_mul(cols).is_some() =>
                    {
                        XlView::Multi(XlCells {
                            first: array.lparray,
                            rows,
                            cols,
                            payload: PhantomData,
                        })
                    }
                    _ => XlView::Err(XlError::Value),
                }
            }
            _ => XlView::Err(XlError::Value),
        }
    }

    /// The bare value. Its payload is only valid for `'a`.
    pub(crate) fn oper(self) -> XLOPER12 {
        self.oper
    }

    /// The areas of a reference; `None` for any other value.
    pub(crate) fn areas(self) -> Option<Vec<XLREF12>> {
        let val = self.oper.val;
        match self.oper.base_type() {
            // SAFETY: the type says that this arm is initialised.
            sys::xltypeSRef => Some(vec![unsafe { val.sref.r#ref }]),
            sys::xltypeRef => {
                // SAFETY: as above.
                let table = unsafe { val.mref.lpmref };
                if table.is_null() {
                    return Some(Vec::new());
                }
                // SAFETY: the table holds `count` areas after its header, and
                // `from_ptr` requires it to be readable.
                unsafe {
                    let count = ptr::addr_of!((*table).count).read_unaligned();
                    let first = ptr::addr_of!((*table).reftbl).cast::<XLREF12>();
                    let area = |i| first.add(i).read_unaligned();
                    Some((0..usize::from(count)).map(area).collect())
                }
            }
            _ => None,
        }
    }

    /// The sheet of a reference that names one.
    pub(crate) fn sheet_id(self) -> Option<sys::IDSHEET> {
        if self.oper.base_type() != sys::xltypeRef {
            return None;
        }
        // SAFETY: the type says that this arm is initialised.
        Some(unsafe { self.oper.val.mref.idSheet })
    }

    /// Like [`view`](Self::view), but a 1x1 array reads as its only cell.
    pub fn scalar_view(self) -> XlView<'a> {
        match self.view() {
            XlView::Multi(cells) if cells.len() == 1 => {
                cells.iter().next().map_or(XlView::Nil, XlRef::view)
            }
            view => view,
        }
    }

    /// Copies into an owned value. Invalid UTF-16 becomes U+FFFD.
    pub fn to_value(self) -> XlValue {
        match self.view() {
            XlView::Num(n) => XlValue::Num(n),
            XlView::Str(units) => XlValue::Str(String::from_utf16_lossy(units)),
            XlView::Bool(b) => XlValue::Bool(b),
            XlView::Err(e) => XlValue::Err(e),
            XlView::Int(i) => XlValue::Int(i),
            XlView::Missing => XlValue::Missing,
            XlView::Nil => XlValue::Nil,
            XlView::Multi(cells) => {
                let values = cells.iter().map(XlRef::to_value).collect();
                XlArray::new(cells.rows, cells.cols, values)
                    .map_or_else(XlValue::Err, XlValue::Multi)
            }
        }
    }
}

impl<'a> XlCells<'a> {
    pub fn rows(&self) -> usize {
        self.rows
    }

    pub fn cols(&self) -> usize {
        self.cols
    }

    pub fn len(&self) -> usize {
        self.rows * self.cols
    }

    pub fn is_empty(&self) -> bool {
        self.len() == 0
    }

    /// The cell at a row-major position. Panics outside the array.
    pub(crate) fn at(self, index: usize) -> XlRef<'a> {
        assert!(index < self.len());
        // SAFETY: XlCells is only built by XlRef::view from a valid array
        // of rows * cols cells, which live for 'a.
        unsafe { XlRef::from_ptr(self.first.add(index)) }
    }

    pub fn iter(self) -> impl Iterator<Item = XlRef<'a>> {
        (0..self.len()).map(move |i| self.at(i))
    }
}

fn scalar(xltype: u32, val: XLOPER12Val) -> XLOPER12 {
    XLOPER12 { val, xltype }
}

/// Length-prefixed UTF-16, cut at `max` units without splitting a character.
pub(crate) fn counted_utf16(text: &str, max: usize) -> Box<[u16]> {
    let max = max.min(MAX_STR_UNITS);
    let mut units = Vec::with_capacity(text.len().min(max) + 1);
    units.push(0);
    let mut buffer = [0; 2];
    for c in text.chars() {
        let encoded = c.encode_utf16(&mut buffer);
        if units.len() - 1 + encoded.len() > max {
            break;
        }
        units.extend_from_slice(encoded);
    }
    // At most MAX_STR_UNITS, so this cannot wrap.
    units[0] = (units.len() - 1) as u16;
    units.into_boxed_slice()
}

fn encode_str(text: &str, max: usize) -> XLOPER12 {
    let str = Box::into_raw(counted_utf16(text, max)).cast::<u16>();
    scalar(sys::xltypeStr, XLOPER12Val { str })
}

/// Allocates the payload; the caller must pass the result to [`free_payload`].
fn encode(value: &XlValue) -> XLOPER12 {
    match value {
        XlValue::Num(num) => scalar(sys::xltypeNum, XLOPER12Val { num: *num }),
        XlValue::Str(text) => encode_str(text, MAX_STR_UNITS),
        XlValue::Bool(b) => scalar(
            sys::xltypeBool,
            XLOPER12Val {
                xbool: i32::from(*b),
            },
        ),
        XlValue::Err(e) => scalar(sys::xltypeErr, XLOPER12Val { err: e.code() }),
        XlValue::Int(w) => scalar(sys::xltypeInt, XLOPER12Val { w: *w }),
        XlValue::Missing => scalar(sys::xltypeMissing, XLOPER12Val { w: 0 }),
        XlValue::Nil => XLOPER12::NIL,
        XlValue::Multi(array) => {
            let (Ok(rows), Ok(columns)) =
                (i32::try_from(array.rows()), i32::try_from(array.cols()))
            else {
                return encode(&XlValue::Err(XlError::Value));
            };
            let cells: Box<[XLOPER12]> = array.cells().iter().map(encode).collect();
            let lparray = Box::into_raw(cells).cast::<XLOPER12>();
            let array = XLOPER12Array {
                lparray,
                rows,
                columns,
            };
            scalar(sys::xltypeMulti, XLOPER12Val { array })
        }
    }
}

/// Releases everything `encode` allocated for this value, but not the root.
///
/// # Safety
///
/// `oper` must come from [`encode`] or [`numbers_into_dll_owned`] with its payload
/// unmodified, and must not be used or freed again.
unsafe fn free_payload(oper: &XLOPER12) {
    match oper.base_type() {
        sys::xltypeStr => {
            // SAFETY: `encode_str` stored a Box<[u16]> of prefix + 1 units.
            unsafe {
                let text = oper.val.str;
                let len = usize::from(*text) + 1;
                drop(Box::from_raw(ptr::slice_from_raw_parts_mut(text, len)));
            }
        }
        sys::xltypeMulti => {
            // SAFETY: `encode` stored a Box<[XLOPER12]> of rows * columns cells
            // (both non-negative), each of which it had encoded itself.
            unsafe {
                let array = oper.val.array;
                let len = array.rows as usize * array.columns as usize;
                let cells = Box::from_raw(ptr::slice_from_raw_parts_mut(array.lparray, len));
                for cell in &cells {
                    free_payload(cell);
                }
            }
        }
        _ => {}
    }
}

thread_local! {
    /// The last result of this thread that has no payload. It needs no destructor, so it can
    /// be used for as long as the thread runs.
    static SCALAR: Cell<XLOPER12> = const { Cell::new(XLOPER12::NIL) };
}

/// The result of a function that Excel called on this thread.
///
/// Numbers, booleans, errors and empty values are valid until the next such result of the
/// thread. They do not have `xlbitDLLFree`, because calling `xlAutoFree12` takes Excel
/// many times as long as everything else. That is sound because Excel copies a result
/// before it calls anything else on the same thread; see docs/ABI-NOTES.md. Everything
/// else is like [`into_dll_owned`].
pub(crate) fn into_result(value: XlValue) -> LPXLOPER12 {
    let value = value.into_returnable();
    if matches!(value, XlValue::Str(_) | XlValue::Multi(_)) {
        return into_dll_owned(value);
    }
    let oper = encode(&value);
    SCALAR.with(|scalar| {
        scalar.set(oper);
        scalar.as_ptr()
    })
}

/// Moves a value to the heap for Excel, which gives it back via `xlAutoFree12`.
pub(crate) fn into_dll_owned(value: XlValue) -> LPXLOPER12 {
    let mut oper = encode(&value.into_returnable());
    oper.xltype |= sys::xlbitDLLFree;
    Box::into_raw(Box::new(oper))
}

/// Like [`into_dll_owned`] for `rows` x `cols` numbers or errors, which are
/// written directly in Excel's format. `cell` gets the row-major position.
/// A NaN or infinity becomes `#NUM!`.
pub(crate) fn numbers_into_dll_owned(
    rows: usize,
    cols: usize,
    mut cell: impl FnMut(usize) -> Result<f64, XlError>,
) -> Result<LPXLOPER12, XlError> {
    let len = cell_count(rows, cols)?;
    let mut cells = reserve(len)?;
    cells.extend((0..len).map(|i| match cell(i) {
        Ok(num) if num.is_finite() => scalar(sys::xltypeNum, XLOPER12Val { num }),
        Ok(_) => scalar(sys::xltypeErr, XLOPER12Val { err: sys::xlerrNum }),
        Err(e) => scalar(sys::xltypeErr, XLOPER12Val { err: e.code() }),
    }));
    let array = XLOPER12Array {
        lparray: Box::into_raw(cells.into_boxed_slice()).cast::<XLOPER12>(),
        // Worksheet dimensions fit.
        rows: rows as i32,
        columns: cols as i32,
    };
    let root = scalar(sys::xltypeMulti | sys::xlbitDLLFree, XLOPER12Val { array });
    Ok(Box::into_raw(Box::new(root)))
}

/// Frees a value created by [`into_dll_owned`] or [`numbers_into_dll_owned`]. Null and
/// results in the memory of a thread, which lack `xlbitDLLFree`, are ignored.
///
/// # Safety
///
/// `oper` must be null or come from one of these two or from [`into_result`] with its type
/// unchanged, and not be freed twice.
pub(crate) unsafe fn free_dll_owned(oper: LPXLOPER12) {
    // SAFETY: a live value per the contract, if it is not null.
    if !oper.is_null() && unsafe { (*oper).xltype } & sys::xlbitDLLFree != 0 {
        // SAFETY: with this bit it is a live Box<XLOPER12> we encoded.
        unsafe {
            let root = Box::from_raw(oper);
            free_payload(&root);
        }
    }
}

/// An encoded value that this side keeps, for arguments of calls into Excel.
pub(crate) struct OwnedOper(XLOPER12);

impl OwnedOper {
    pub fn new(value: &XlValue) -> Self {
        Self(encode(value))
    }

    /// A string cut at `max` UTF-16 units.
    pub fn text(text: &str, max: usize) -> Self {
        Self(encode_str(text, max))
    }

    /// For passing to Excel, which must treat it as read-only.
    pub fn as_ptr(&mut self) -> LPXLOPER12 {
        &mut self.0
    }

    #[cfg(test)]
    pub fn borrow(&self) -> XlRef<'_> {
        // SAFETY: we own a valid value that outlives the borrow.
        unsafe { XlRef::from_ptr(&self.0) }
    }
}

impl Drop for OwnedOper {
    fn drop(&mut self) {
        // SAFETY: created by `encode` in the constructors and freed only here.
        unsafe { free_payload(&self.0) };
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::IntoXl;

    fn round_trip(value: XlValue) {
        assert_eq!(OwnedOper::new(&value).borrow().to_value(), value);
    }

    fn text_round_trip(text: &str) -> String {
        match OwnedOper::new(&XlValue::Str(text.into()))
            .borrow()
            .to_value()
        {
            XlValue::Str(s) => s,
            other => panic!("not a string: {other:?}"),
        }
    }

    #[test]
    fn scalars_round_trip() {
        for value in [
            XlValue::Num(-1.5),
            XlValue::Bool(true),
            XlValue::Bool(false),
            XlValue::Int(i32::MIN),
            XlValue::Missing,
            XlValue::Nil,
            XlValue::Err(XlError::NA),
        ] {
            round_trip(value);
        }
    }

    #[test]
    fn arrays_round_trip_in_row_major_order() {
        let cells = vec![
            XlValue::Num(1.0),
            XlValue::Str("two".into()),
            XlValue::Nil,
            XlValue::Err(XlError::Div0),
            XlValue::Bool(true),
            XlValue::Str(String::new()),
        ];
        let array = XlArray::new(2, 3, cells).unwrap();
        assert_eq!(array.get(1, 0), Some(&XlValue::Err(XlError::Div0)));
        round_trip(XlValue::Multi(array.clone()));
        round_trip(XlValue::Multi(XlArray::row(vec![
            XlValue::Multi(array),
            XlValue::Nil,
        ])));
        round_trip(XlValue::Multi(XlArray::new(0, 3, vec![]).unwrap()));
    }

    #[test]
    fn strings_round_trip() {
        for text in ["", "a", "안녕하세요", "𝄞 clef 😀", "embedded \0 nul"] {
            assert_eq!(text_round_trip(text), text);
        }
        assert_eq!(&*counted_utf16("", MAX_STR_UNITS), &[0]);
        assert_eq!(&*counted_utf16("😀", MAX_STR_UNITS), &[2, 0xD83D, 0xDE00]);
    }

    #[test]
    fn long_strings_are_cut_between_characters() {
        let exact = "x".repeat(MAX_STR_UNITS);
        assert_eq!(text_round_trip(&exact), exact);
        assert_eq!(text_round_trip(&(exact.clone() + "y")), exact);
        // The pair would straddle the limit, so it is dropped entirely.
        let straddling = "x".repeat(MAX_STR_UNITS - 1) + "😀";
        assert_eq!(text_round_trip(&straddling), "x".repeat(MAX_STR_UNITS - 1));
        let pairs = "😀".repeat(20_000);
        assert_eq!(text_round_trip(&pairs), "😀".repeat(16_383));
    }

    #[test]
    fn lone_surrogate_is_replaced() {
        let mut units = [1u16, 0xD800];
        let oper = scalar(
            sys::xltypeStr,
            XLOPER12Val {
                str: units.as_mut_ptr(),
            },
        );
        // SAFETY: `units` is a valid counted string that outlives the borrow.
        let value = unsafe { XlRef::from_ptr(&oper) }.to_value();
        assert_eq!(value, XlValue::Str("\u{FFFD}".into()));
    }

    #[test]
    fn unusual_inputs_are_safe() {
        // SAFETY: null is explicitly allowed.
        assert_eq!(
            unsafe { XlRef::from_ptr(ptr::null()) }.to_value(),
            XlValue::Missing
        );
        let negative = XLOPER12Array {
            lparray: ptr::null_mut(),
            rows: -1,
            columns: 1,
        };
        for oper in [
            scalar(sys::xltypeMulti, XLOPER12Val { array: negative }),
            scalar(sys::xltypeSRef, XLOPER12Val { w: 0 }),
        ] {
            // SAFETY: neither value makes the decoder follow a pointer.
            let value = unsafe { XlRef::from_ptr(&oper) }.to_value();
            assert_eq!(value, XlValue::Err(XlError::Value));
        }
    }

    #[test]
    fn results_without_payload_use_the_memory_of_the_thread() {
        // SAFETY (all blocks below): each result is live when it is read.
        let xltype = |oper: LPXLOPER12| unsafe { (*oper).xltype };
        let read = |oper: LPXLOPER12| unsafe { XlRef::from_ptr(oper) }.to_value();
        let first = into_result(XlValue::Num(1.0));
        for value in [
            XlValue::Num(-1.5),
            XlValue::Bool(true),
            XlValue::Int(7),
            XlValue::Err(XlError::NA),
            XlValue::Nil,
        ] {
            let result = into_result(value.clone());
            assert_eq!((result, read(result)), (first, value));
            assert_eq!(xltype(result) & sys::xlbitDLLFree, 0);
            // SAFETY: allowed, and does nothing.
            unsafe { free_dll_owned(result) };
        }
        assert_eq!(
            read(into_result(XlValue::Num(f64::NAN))),
            XlValue::Err(XlError::Num)
        );
        let scalar = into_result(XlValue::Num(3.0));
        for value in [XlValue::Str("a".into()), vec![1.0, 2.0].into_xl()] {
            let result = into_result(value.clone());
            assert_ne!(xltype(result) & sys::xlbitDLLFree, 0);
            assert_eq!(read(result), value);
            // SAFETY: freed once.
            unsafe { free_dll_owned(result) };
        }
        assert_eq!(read(scalar), XlValue::Num(3.0));
    }

    #[test]
    fn misaligned_root_is_readable() {
        let mut bytes = [0u8; 40];
        // SAFETY: 32 bytes fit at offset 4, and the access is unaligned.
        let value = unsafe {
            let slot = bytes.as_mut_ptr().add(4).cast::<XLOPER12>();
            slot.write_unaligned(scalar(sys::xltypeNum, XLOPER12Val { num: 7.0 }));
            XlRef::from_ptr(slot).to_value()
        };
        assert_eq!(value, XlValue::Num(7.0));
    }
}
