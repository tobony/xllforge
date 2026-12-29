//! Boundary module: the COM side of real-time data. Excel finds the server through a ProgID in
//! the registry of the user and a class object that exists only in this process, creates
//! it, and calls it on its main thread. See docs/RTD.md.
//!
//! All state lives in statics, and the COM objects are only handles to it. So it does not matter if
//! Excel keeps one longer than expected, as long as the code stays in memory. For that,
//! [`close`] gives the reference to the DLL back only if no object is left.

use std::ffi::c_void;
use std::mem::{align_of, offset_of, size_of};

use super::hub::Value;
use crate::{XlError, XlFailure, XlValue};

#[repr(C)]
#[derive(Clone, Copy, PartialEq, Eq)]
struct Guid(u32, u16, u16, [u8; 8]);

#[repr(C)]
#[derive(Clone, Copy)]
struct Variant {
    vt: u16,
    reserved: [u16; 3],
    data: VariantData,
}

#[repr(C)]
#[derive(Clone, Copy)]
union VariantData {
    number: f64,
    boolean: i16,
    scode: i32,
    bstr: *mut u16,
    pointer: *mut c_void,
    /// The largest member, which only records use.
    record: [*mut c_void; 2],
}

const VT_EMPTY: u16 = 0;
const VT_R8: u16 = 5;
const VT_I4: u16 = 3;
const VT_BSTR: u16 = 8;
const VT_DISPATCH: u16 = 9;
const VT_ERROR: u16 = 10;
const VT_BOOL: u16 = 11;
const VT_VARIANT: u16 = 12;
const VT_UNKNOWN: u16 = 13;
const VT_ARRAY: u16 = 0x2000;
const VT_BYREF: u16 = 0x4000;

type Hresult = i32;
const S_OK: Hresult = 0;
const E_NOTIMPL: Hresult = 0x8000_4001_u32 as i32;
const DISP_E_MEMBERNOTFOUND: Hresult = 0x8002_0003_u32 as i32;
const DISP_E_TYPEMISMATCH: Hresult = 0x8002_0005_u32 as i32;
const E_NOINTERFACE: Hresult = 0x8000_4002_u32 as i32;
const E_POINTER: Hresult = 0x8000_4003_u32 as i32;
const E_FAIL: Hresult = 0x8000_4005_u32 as i32;
const E_UNEXPECTED: Hresult = 0x8000_FFFF_u32 as i32;
const E_OUTOFMEMORY: Hresult = 0x8007_000E_u32 as i32;
const CLASS_E_NOAGGREGATION: Hresult = 0x8004_0110_u32 as i32;
const DISP_E_UNKNOWNNAME: Hresult = 0x8002_0006_u32 as i32;
const DISP_E_NONAMEDARGS: Hresult = 0x8002_0007_u32 as i32;
const DISP_E_BADPARAMCOUNT: Hresult = 0x8002_000E_u32 as i32;

const IID_UNKNOWN: Guid = Guid(0, 0, 0, [0xC0, 0, 0, 0, 0, 0, 0, 0x46]);
const IID_CLASS_FACTORY: Guid = Guid(1, 0, 0, [0xC0, 0, 0, 0, 0, 0, 0, 0x46]);
const IID_DISPATCH: Guid = Guid(0x0002_0400, 0, 0, [0xC0, 0, 0, 0, 0, 0, 0, 0x46]);
const IID_RTD_SERVER: Guid = Guid(
    0xEC0E_6191,
    0xDB51,
    0x11D3,
    [0x8F, 0x3E, 0x00, 0xC0, 0x4F, 0x36, 0x51, 0xB8],
);

const IID_UPDATE_EVENT: Guid = Guid(
    0xA437_88C1,
    0xD91B,
    0x11D3,
    [0x8F, 0x39, 0x00, 0xC0, 0x4F, 0x36, 0x51, 0xB8],
);

/// The methods by name, which is how Excel calls them, with their numbers in the type library.
const METHODS: [(&str, i32); 6] = [
    ("ServerStart", 10),
    ("ConnectData", 11),
    ("RefreshData", 12),
    ("DisconnectData", 13),
    ("Heartbeat", 14),
    ("ServerTerminate", 15),
];

/// Arguments of a call by number. They are in reverse order.
#[repr(C)]
struct Arguments {
    values: *mut Variant,
    names: *mut i32,
    count: u32,
    named: u32,
}

type QueryInterface =
    unsafe extern "system" fn(*mut c_void, *const Guid, *mut *mut c_void) -> Hresult;
type Count = unsafe extern "system" fn(*mut c_void) -> u32;

#[repr(C)]
struct UnknownVtable {
    query_interface: QueryInterface,
    add_ref: Count,
    release: Count,
}

#[repr(C)]
struct DispatchVtable {
    unknown: UnknownVtable,
    get_type_info_count: unsafe extern "system" fn(*mut c_void, *mut u32) -> Hresult,
    get_type_info: unsafe extern "system" fn(*mut c_void, u32, u32, *mut *mut c_void) -> Hresult,
    get_ids_of_names: unsafe extern "system" fn(
        *mut c_void,
        *const Guid,
        *const *const u16,
        u32,
        u32,
        *mut i32,
    ) -> Hresult,
    invoke: unsafe extern "system" fn(
        *mut c_void,
        i32,
        *const Guid,
        u32,
        u16,
        *mut Arguments,
        *mut Variant,
        *mut c_void,
        *mut u32,
    ) -> Hresult,
}

#[repr(C)]
struct RtdServerVtable {
    dispatch: DispatchVtable,
    server_start: unsafe extern "system" fn(*mut c_void, *mut UpdateEvent, *mut i32) -> Hresult,
    connect_data: unsafe extern "system" fn(
        *mut c_void,
        i32,
        *mut *mut c_void,
        *mut i16,
        *mut Variant,
    ) -> Hresult,
    refresh_data: unsafe extern "system" fn(*mut c_void, *mut i32, *mut *mut c_void) -> Hresult,
    disconnect_data: unsafe extern "system" fn(*mut c_void, i32) -> Hresult,
    heartbeat: unsafe extern "system" fn(*mut c_void, *mut i32) -> Hresult,
    server_terminate: unsafe extern "system" fn(*mut c_void) -> Hresult,
}

#[repr(C)]
struct ClassFactoryVtable {
    unknown: UnknownVtable,
    create_instance: unsafe extern "system" fn(
        *mut c_void,
        *mut c_void,
        *const Guid,
        *mut *mut c_void,
    ) -> Hresult,
    lock_server: unsafe extern "system" fn(*mut c_void, i32) -> Hresult,
}

/// Excel's side: `IRTDUpdateEvent`.
#[repr(C)]
struct UpdateEvent {
    vtable: *const UpdateEventVtable,
}

#[repr(C)]
struct UpdateEventVtable {
    dispatch: DispatchVtable,
    update_notify: unsafe extern "system" fn(*mut UpdateEvent) -> Hresult,
    get_heartbeat_interval: unsafe extern "system" fn(*mut UpdateEvent, *mut i32) -> Hresult,
    put_heartbeat_interval: unsafe extern "system" fn(*mut UpdateEvent, i32) -> Hresult,
    disconnect: unsafe extern "system" fn(*mut UpdateEvent) -> Hresult,
}

// The slots are those of the type library of Excel 16; see docs/RTD.md.
const _: () = {
    const POINTER: usize = size_of::<usize>();
    assert!(size_of::<Guid>() == 16 && align_of::<Guid>() == 4);
    assert!(size_of::<Variant>() == 8 + 2 * POINTER && offset_of!(Variant, data) == 8);
    assert!(size_of::<Arguments>() == 2 * POINTER + 8);
    assert!(size_of::<UnknownVtable>() == 3 * POINTER);
    assert!(size_of::<DispatchVtable>() == 7 * POINTER);
    assert!(size_of::<ClassFactoryVtable>() == 5 * POINTER);
    assert!(size_of::<RtdServerVtable>() == 13 * POINTER);
    assert!(offset_of!(RtdServerVtable, server_start) == 7 * POINTER);
    assert!(offset_of!(RtdServerVtable, connect_data) == 8 * POINTER);
    assert!(offset_of!(RtdServerVtable, refresh_data) == 9 * POINTER);
    assert!(offset_of!(RtdServerVtable, disconnect_data) == 10 * POINTER);
    assert!(offset_of!(RtdServerVtable, heartbeat) == 11 * POINTER);
    assert!(offset_of!(RtdServerVtable, server_terminate) == 12 * POINTER);
    assert!(size_of::<UpdateEventVtable>() == 11 * POINTER);
    assert!(offset_of!(UpdateEventVtable, update_notify) == 7 * POINTER);
    assert!(offset_of!(UpdateEventVtable, disconnect) == 10 * POINTER);
};
#[cfg(all(windows, target_pointer_width = "64"))]
const _: () = assert!(size_of::<Variant>() == 24 && align_of::<Variant>() == 8);
#[cfg(all(windows, target_pointer_width = "32"))]
const _: () = assert!(size_of::<Variant>() == 16 && align_of::<Variant>() == 8);

/// A ProgID may have 39 characters and no punctuation except periods. Part of it is the name
/// of the package, so that people recognise it.
fn prog_id(package: &str, copy: u32) -> String {
    const PREFIX: &str = "xllforge.";
    const SPACE: usize = 39 - PREFIX.len();
    let mut name: String = package
        .chars()
        .filter(char::is_ascii_alphanumeric)
        .collect();
    let suffix = match copy {
        0 => String::new(),
        n => format!(".{}", n + 1),
    };
    // Two packages may get the same name. That is harmless: the class object belongs to one
    // process, and in one process each add-in gets another `copy`.
    name.truncate(SPACE - suffix.len());
    format!("{PREFIX}{name}{suffix}")
}

/// The CLSID is computed from the ProgID, so that every start uses the same one. Version 8
/// of RFC 9562 is for such identifiers.
fn class_id(prog_id: &str) -> Guid {
    let bytes = hash(prog_id.as_bytes()).to_be_bytes();
    let part = |i: usize| u16::from_be_bytes([bytes[i], bytes[i + 1]]);
    let mut end = [0; 8];
    end.copy_from_slice(&bytes[8..]);
    end[0] = end[0] & 0x3F | 0x80;
    Guid(
        u32::from(part(0)) << 16 | u32::from(part(2)),
        part(4),
        part(6) & 0x0FFF | 0x8000,
        end,
    )
}

/// FNV-1a with 128 bits.
fn hash(bytes: &[u8]) -> u128 {
    bytes
        .iter()
        .fold(0x6c62272e07bb014262b821756295c58d, |hash, byte| {
            (hash ^ u128::from(*byte)).wrapping_mul(0x0000000001000000000000000000013B)
        })
}

/// `{EC0E6191-DB51-11D3-8F3E-00C04F3651B8}`
fn guid_text(Guid(a, b, c, d): Guid) -> String {
    let [d0, d1, rest @ ..] = d;
    let rest: String = rest.iter().map(|byte| format!("{byte:02X}")).collect();
    format!("{{{a:08X}-{b:04X}-{c:04X}-{d0:02X}{d1:02X}-{rest}}}")
}

#[cfg(windows)]
mod windows;

/// Makes the server available to Excel. Problems are reported when a cell needs it.
#[cfg(windows)]
pub(super) fn open(package: &str) {
    windows::open(package);
}

/// Called before each use. Returns the ProgID.
#[cfg(windows)]
pub(super) fn prepare() -> Result<String, XlFailure> {
    windows::prepare()
}

/// Asks the main thread to notify Excel; works on every thread.
#[cfg(windows)]
pub(super) fn post() -> bool {
    windows::post()
}

/// Whether Excel is using the server.
#[cfg(windows)]
pub(super) fn is_started() -> bool {
    windows::is_started()
}

/// Undoes [`open`]. All topics must have ended. The argument says whether all threads have.
#[cfg(windows)]
pub(super) fn close(threads_ended: bool) {
    windows::close(threads_ended);
}

#[cfg(not(windows))]
pub(super) fn open(_: &str) {}

#[cfg(not(windows))]
pub(super) fn prepare() -> Result<String, XlFailure> {
    Err("real-time data needs Windows".into())
}

#[cfg(not(windows))]
pub(super) fn post() -> bool {
    false
}

#[cfg(not(windows))]
pub(super) fn is_started() -> bool {
    false
}

#[cfg(not(windows))]
pub(super) fn close(_: bool) {}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn prog_ids_follow_the_rules() {
        assert_eq!(prog_id("xllforge-hello", 0), "xllforge.xllforgehello");
        assert_eq!(prog_id("xllforge-hello", 1), "xllforge.xllforgehello.2");
        for copy in [0, 1, 99] {
            let long = prog_id(&"long-name".repeat(9), copy);
            assert_eq!(long.len(), 39);
            assert!(long.chars().all(|c| c.is_ascii_alphanumeric() || c == '.'));
        }
    }

    #[test]
    fn class_ids_are_stable_and_different() {
        // Never change this: workbooks and registries may contain it.
        let text = |name| guid_text(class_id(name));
        assert_eq!(
            text("xllforge.xllforge"),
            "{10427CD3-D5B3-8B67-99A1-D19780BE010F}"
        );
        assert_ne!(text("xllforge.a"), text("xllforge.b"));
        assert_eq!(
            guid_text(IID_RTD_SERVER),
            "{EC0E6191-DB51-11D3-8F3E-00C04F3651B8}"
        );
    }
}
