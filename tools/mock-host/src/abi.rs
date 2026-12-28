//! The few Excel C API types and constants the mock host needs.

/// Counted UTF-16 strings hold at most this many code units.
pub const MAX_STR: usize = 32767;

pub const XLTYPE_NUM: u32 = 0x0001;
pub const XLTYPE_STR: u32 = 0x0002;
pub const XLTYPE_BOOL: u32 = 0x0004;
pub const XLTYPE_ERR: u32 = 0x0010;
pub const XLTYPE_MULTI: u32 = 0x0040;
pub const XLTYPE_MISSING: u32 = 0x0080;
pub const XLTYPE_NIL: u32 = 0x0100;
pub const XLTYPE_INT: u32 = 0x0800;
pub const XLBIT_XLFREE: u32 = 0x1000;
pub const XLBIT_DLLFREE: u32 = 0x4000;
/// Everything that is a type rather than an ownership flag.
pub const XLTYPE_MASK: u32 = 0x0fff;

pub const XLRET_SUCCESS: i32 = 0;
pub const XLRET_INV_XLFN: i32 = 2;
pub const XLRET_INV_COUNT: i32 = 4;
pub const XLRET_INV_XLOPER: i32 = 8;
pub const XLRET_FAILED: i32 = 32;

pub const XL_FREE: i32 = 0x4000;
pub const XL_COERCE: i32 = 0x4002;
pub const XL_GET_NAME: i32 = 0x4009;
pub const XLF_SET_NAME: i32 = 88;
pub const XLF_REGISTER: i32 = 149;
pub const XLF_UNREGISTER: i32 = 201;

pub const ERR_VALUE: i32 = 15;
pub const ERR_NUM: i32 = 36;
const ERRORS: [(i32, &str); 8] = [
    (0, "#NULL!"),
    (7, "#DIV/0!"),
    (ERR_VALUE, "#VALUE!"),
    (23, "#REF!"),
    (29, "#NAME?"),
    (ERR_NUM, "#NUM!"),
    (42, "#N/A"),
    (43, "#GETTING_DATA"),
];

pub fn error_text(code: i32) -> Option<&'static str> {
    ERRORS.iter().find(|e| e.0 == code).map(|e| e.1)
}

pub fn error_code(text: &str) -> Option<i32> {
    ERRORS.iter().find(|e| e.1 == text).map(|e| e.0)
}

#[repr(C)]
#[derive(Clone, Copy)]
pub struct XlArray {
    pub lparray: *mut Xloper12,
    pub rows: i32,
    pub columns: i32,
}

#[repr(C)]
#[derive(Clone, Copy)]
pub union XlVal {
    pub num: f64,
    pub str: *mut u16,
    pub xbool: i32,
    pub err: i32,
    pub w: i32,
    pub array: XlArray,
    /// Stands in for the reference and flow members, which are the largest.
    pub raw: [u64; 3],
}

#[repr(C)]
#[derive(Clone, Copy)]
pub struct Xloper12 {
    pub val: XlVal,
    pub xltype: u32,
}

const _: () = assert!(size_of::<Xloper12>() == 32);
const _: () = assert!(align_of::<Xloper12>() == 8);
const _: () = assert!(std::mem::offset_of!(Xloper12, xltype) == 24);
const _: () = assert!(std::mem::offset_of!(XlArray, rows) == size_of::<*mut Xloper12>());

/// Limits of a worksheet.
pub const MAX_ROWS: usize = 1_048_576;
pub const MAX_COLS: usize = 16_384;

/// Header of a numeric block; `rows * columns` doubles follow it.
#[repr(C)]
#[derive(Clone, Copy)]
pub struct Fp12 {
    pub rows: i32,
    pub columns: i32,
}

const _: () = assert!(size_of::<Fp12>() == size_of::<f64>());

impl Xloper12 {
    pub const fn nil() -> Self {
        Self {
            val: XlVal { raw: [0; 3] },
            xltype: XLTYPE_NIL,
        }
    }
}
