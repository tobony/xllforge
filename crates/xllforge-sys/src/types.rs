//! `#[repr(C)]` data types.

use core::ffi::c_void;
use core::fmt;

pub type RW = i32;
pub type COL = i32;
/// Pointer-sized (DWORD_PTR in C).
pub type IDSHEET = usize;
/// UTF-16 code unit.
pub type XCHAR = u16;
pub type LPXLOPER12 = *mut XLOPER12;

/// One rectangular reference; all bounds are zero-based and inclusive.
#[repr(C)]
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct XLREF12 {
    pub rwFirst: RW,
    pub rwLast: RW,
    pub colFirst: COL,
    pub colLast: COL,
}

/// Several references. Variable length: `reftbl` really has `count` entries.
#[repr(C)]
#[derive(Clone, Copy, Debug)]
pub struct XLMREF12 {
    pub count: u16,
    pub reftbl: [XLREF12; 1],
}

/// Plain numeric array. Variable length: `array` really has
/// `rows * columns` row-major entries.
#[repr(C)]
#[derive(Clone, Copy, Debug)]
pub struct FP12 {
    pub rows: i32,
    pub columns: i32,
    pub array: [f64; 1],
}

#[repr(C)]
#[derive(Clone, Copy)]
pub struct XLOPER12SRef {
    /// Always 1.
    pub count: u16,
    pub r#ref: XLREF12,
}

#[repr(C)]
#[derive(Clone, Copy)]
pub struct XLOPER12MRef {
    pub lpmref: *mut XLMREF12,
    pub idSheet: IDSHEET,
}

#[repr(C)]
#[derive(Clone, Copy)]
pub struct XLOPER12Array {
    pub lparray: *mut XLOPER12,
    pub rows: RW,
    pub columns: COL,
}

#[repr(C)]
#[derive(Clone, Copy)]
pub union XLOPER12FlowValue {
    pub level: i32,
    pub tbctrl: i32,
    pub idSheet: IDSHEET,
}

#[repr(C)]
#[derive(Clone, Copy)]
pub struct XLOPER12Flow {
    pub valflow: XLOPER12FlowValue,
    pub rw: RW,
    pub col: COL,
    pub xlflow: u8,
}

#[repr(C)]
#[derive(Clone, Copy)]
pub union XLOPER12BigDataHandle {
    pub lpbData: *mut u8,
    pub hdata: *mut c_void,
}

#[repr(C)]
#[derive(Clone, Copy)]
pub struct XLOPER12BigData {
    pub h: XLOPER12BigDataHandle,
    /// C `long`, which is 32 bits on both Windows targets.
    pub cbData: i32,
}

/// Payload of an [`XLOPER12`]; `xltype` says which arm is live.
#[repr(C)]
#[derive(Clone, Copy)]
pub union XLOPER12Val {
    pub num: f64,
    /// Counted string: the first unit is the length, no terminator.
    pub str: *mut XCHAR,
    pub xbool: i32,
    pub err: i32,
    pub w: i32,
    pub sref: XLOPER12SRef,
    pub mref: XLOPER12MRef,
    pub array: XLOPER12Array,
    pub flow: XLOPER12Flow,
    pub bigdata: XLOPER12BigData,
}

/// Excel's variant type.
#[repr(C)]
#[derive(Clone, Copy)]
pub struct XLOPER12 {
    pub val: XLOPER12Val,
    pub xltype: u32,
}

impl XLOPER12 {
    pub const NIL: Self = Self {
        val: XLOPER12Val { w: 0 },
        xltype: crate::xltypeNil,
    };

    /// The type without ownership bits.
    pub const fn base_type(&self) -> u32 {
        self.xltype & crate::xltypeMask
    }
}

impl fmt::Debug for XLOPER12 {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        write!(f, "XLOPER12 {{ xltype: {:#06x}, .. }}", self.xltype)
    }
}

// Layout checks, evaluated by `cargo check` for each target. Other 32-bit
// targets (i686 Linux) align f64 to 4 bytes, so 32-bit is checked on MSVC only.
#[cfg(any(target_env = "msvc", target_pointer_width = "64"))]
const _: () = {
    use core::mem::{align_of, offset_of, size_of};

    assert!(size_of::<XLOPER12>() == 32);
    assert!(align_of::<XLOPER12>() == 8);
    assert!(offset_of!(XLOPER12, val) == 0);
    assert!(offset_of!(XLOPER12, xltype) == 24);
    assert!(size_of::<XLOPER12Val>() == 24);

    assert!(size_of::<XLREF12>() == 16);
    assert!(size_of::<XLMREF12>() == 20);
    assert!(offset_of!(XLMREF12, reftbl) == 4);
    assert!(size_of::<XLOPER12SRef>() == 20);
    assert!(offset_of!(XLOPER12SRef, r#ref) == 4);
    assert!(size_of::<FP12>() == 16);
    assert!(align_of::<FP12>() == 8);
    assert!(offset_of!(FP12, array) == 8);

    // Members that follow a pointer or an IDSHEET.
    let ptr = size_of::<usize>();
    assert!(offset_of!(XLOPER12MRef, idSheet) == ptr);
    assert!(size_of::<XLOPER12MRef>() == 2 * ptr);
    assert!(offset_of!(XLOPER12Array, rows) == ptr);
    assert!(offset_of!(XLOPER12Array, columns) == ptr + 4);
    assert!(size_of::<XLOPER12Array>() == ptr + 8);
    assert!(offset_of!(XLOPER12Flow, rw) == ptr);
    assert!(offset_of!(XLOPER12Flow, col) == ptr + 4);
    assert!(offset_of!(XLOPER12Flow, xlflow) == ptr + 8);
    assert!(size_of::<XLOPER12Flow>() == if ptr == 8 { 24 } else { 16 });
    assert!(offset_of!(XLOPER12BigData, cbData) == ptr);
    assert!(size_of::<XLOPER12BigData>() == 2 * ptr);
};
