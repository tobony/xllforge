//! Calls from the add-in into Excel.

use crate::{xlretFailed, XLOPER12};

#[cfg(windows)]
mod win {
    use super::XLOPER12;
    use core::ffi::{c_char, c_void};
    use std::sync::OnceLock;

    /// `MdCallBack12(xlfn, count, args, result)`; note that the result is last.
    pub type MdCallBack12 =
        unsafe extern "system" fn(i32, i32, *mut *mut XLOPER12, *mut XLOPER12) -> i32;

    #[link(name = "kernel32")]
    extern "system" {
        fn GetModuleHandleW(name: *const u16) -> *mut c_void;
        fn GetProcAddress(module: *mut c_void, name: *const c_char) -> *mut c_void;
    }

    /// Looks the callback up once. The host executable cannot change, so a
    /// failed lookup is cached too.
    pub fn callback() -> Option<MdCallBack12> {
        static CALLBACK: OnceLock<Option<MdCallBack12>> = OnceLock::new();
        *CALLBACK.get_or_init(|| {
            // SAFETY: a null name asks for the host executable, and the symbol
            // name is NUL-terminated.
            let address = unsafe {
                let host = GetModuleHandleW(core::ptr::null());
                if host.is_null() {
                    return None;
                }
                GetProcAddress(host, c"MdCallBack12".as_ptr())
            };
            if address.is_null() {
                return None;
            }
            // SAFETY: a host exporting this name implements Excel's documented
            // signature, and the executable stays loaded for the whole process.
            Some(unsafe { core::mem::transmute::<*mut c_void, MdCallBack12>(address) })
        })
    }
}

/// Calls Excel function `xlfn` and returns an `xlret*` status.
///
/// Returns [`xlretFailed`] when the host does not export `MdCallBack12`,
/// which is always the case outside Windows.
///
/// # Safety
///
/// - Must run while Excel is calling into the add-in, on that thread. Only
///   [`xlAsyncReturn`](crate::xlAsyncReturn) is allowed on every thread, at any time
///   before the add-in is unloaded.
/// - Every pointer in `args` must be valid for what `xlfn` expects.
/// - `result` must be null or valid for writing one `XLOPER12`.
///
/// Excel may overwrite the entries of `args`.
pub unsafe fn excel12v(xlfn: i32, result: *mut XLOPER12, args: &mut [*mut XLOPER12]) -> i32 {
    #[cfg(windows)]
    if let (Some(callback), Ok(count)) = (win::callback(), i32::try_from(args.len())) {
        // SAFETY: the caller guarantees the pointers; count matches the slice.
        return unsafe { callback(xlfn, count, args.as_mut_ptr(), result) };
    }
    let _ = (xlfn, result, args);
    xlretFailed
}

#[cfg(all(test, not(windows)))]
mod tests {
    use super::*;

    #[test]
    fn call_without_host_fails_and_leaves_result() {
        let mut result = XLOPER12::NIL;
        // SAFETY: no arguments, and the result is a live local.
        let status = unsafe { excel12v(crate::xlGetName, &mut result, &mut []) };
        assert_eq!(status, xlretFailed);
        assert_eq!(result.xltype, crate::xltypeNil);
    }
}
