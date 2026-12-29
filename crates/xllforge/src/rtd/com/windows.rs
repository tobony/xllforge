//! The objects, the message window and the registration.

use std::ffi::c_void;
use std::ptr::{null, null_mut};
use std::sync::atomic::{AtomicPtr, AtomicU32, AtomicUsize, Ordering};
use std::sync::{Arc, Mutex};
use std::time::Duration;

use xllforge_sys as sys;

use super::super::{current, lock, trace, CallScope};
use super::*;
use crate::boundary::guard;

type Handle = *mut c_void;

#[repr(C)]
struct WindowClass {
    size: u32,
    style: u32,
    procedure: unsafe extern "system" fn(Handle, u32, usize, isize) -> isize,
    class_extra: i32,
    window_extra: i32,
    instance: Handle,
    icon: Handle,
    cursor: Handle,
    background: Handle,
    menu: *const u16,
    name: *const u16,
    small_icon: Handle,
}
const _: () = assert!(size_of::<WindowClass>() == if size_of::<usize>() == 8 { 80 } else { 48 });

#[repr(C)]
struct Bound {
    count: u32,
    lower: i32,
}

#[link(name = "ole32")]
extern "system" {
    fn CoRegisterClassObject(
        class: *const Guid,
        object: *mut c_void,
        context: u32,
        flags: u32,
        cookie: *mut u32,
    ) -> Hresult;
    fn CoRevokeClassObject(cookie: u32) -> Hresult;
    fn CoGetClassObject(
        class: *const Guid,
        context: u32,
        server: *mut c_void,
        interface: *const Guid,
        object: *mut *mut c_void,
    ) -> Hresult;
}

#[link(name = "oleaut32")]
extern "system" {
    fn SysAllocStringLen(text: *const u16, length: u32) -> *mut u16;
    fn SysStringLen(text: *const u16) -> u32;
    fn VariantClear(variant: *mut Variant) -> Hresult;
    fn SafeArrayCreate(vt: u16, dimensions: u32, bounds: *const Bound) -> *mut c_void;
    fn SafeArrayDestroy(array: *mut c_void) -> Hresult;
    fn SafeArrayGetDim(array: *mut c_void) -> u32;
    fn SafeArrayGetVartype(array: *mut c_void, vt: *mut u16) -> Hresult;
    fn SafeArrayGetLBound(array: *mut c_void, dimension: u32, bound: *mut i32) -> Hresult;
    fn SafeArrayGetUBound(array: *mut c_void, dimension: u32, bound: *mut i32) -> Hresult;
    fn SafeArrayAccessData(array: *mut c_void, data: *mut *mut c_void) -> Hresult;
    fn SafeArrayUnaccessData(array: *mut c_void) -> Hresult;
}

#[link(name = "user32")]
extern "system" {
    fn RegisterClassExW(class: *const WindowClass) -> u16;
    fn UnregisterClassW(name: *const u16, instance: Handle) -> i32;
    fn CreateWindowExW(
        extended_style: u32,
        class: *const u16,
        title: *const u16,
        style: u32,
        x: i32,
        y: i32,
        width: i32,
        height: i32,
        parent: Handle,
        menu: Handle,
        instance: Handle,
        parameter: *const c_void,
    ) -> Handle;
    fn DestroyWindow(window: Handle) -> i32;
    fn DefWindowProcW(window: Handle, message: u32, w: usize, l: isize) -> isize;
    fn PostMessageW(window: Handle, message: u32, w: usize, l: isize) -> i32;
    fn SetTimer(window: Handle, id: usize, milliseconds: u32, procedure: *const c_void) -> usize;
    fn KillTimer(window: Handle, id: usize) -> i32;
}

#[link(name = "advapi32")]
extern "system" {
    fn RegCreateKeyExW(
        parent: Handle,
        path: *const u16,
        reserved: u32,
        class: *const u16,
        options: u32,
        access: u32,
        security: *const c_void,
        key: *mut Handle,
        disposition: *mut u32,
    ) -> i32;
    fn RegSetValueExW(
        key: Handle,
        name: *const u16,
        reserved: u32,
        kind: u32,
        data: *const c_void,
        size: u32,
    ) -> i32;
    fn RegGetValueW(
        key: Handle,
        path: *const u16,
        name: *const u16,
        flags: u32,
        kind: *mut u32,
        data: *mut c_void,
        size: *mut u32,
    ) -> i32;
    fn RegCloseKey(key: Handle) -> i32;
    fn RegDeleteTreeW(parent: Handle, path: *const u16) -> i32;
}

#[link(name = "kernel32")]
extern "system" {
    fn CreateMutexW(security: *const c_void, own: i32, name: *const u16) -> Handle;
    fn OpenMutexW(access: u32, inherit: i32, name: *const u16) -> Handle;
    fn CloseHandle(handle: Handle) -> i32;
    fn GetCurrentThreadId() -> u32;
    fn GetModuleHandleExW(flags: u32, address: *const c_void, module: *mut Handle) -> i32;
    fn GetModuleFileNameW(module: Handle, path: *mut u16, size: u32) -> u32;
}

fn wide(text: &str) -> Vec<u16> {
    text.encode_utf16().chain([0]).collect()
}

/// The DLL that contains this code.
fn module() -> Handle {
    const FROM_ADDRESS: u32 = 4;
    const UNCHANGED_REFERENCES: u32 = 2;
    let address = module as fn() -> Handle as *const c_void;
    let mut handle = null_mut();
    // SAFETY: the address is in this module, and the result a live local.
    unsafe { GetModuleHandleExW(FROM_ADDRESS | UNCHANGED_REFERENCES, address, &mut handle) };
    handle
}

// ---------------------------------------------------------------------------
// COM objects

/// Objects and references that somebody outside still holds.
static OUTSTANDING: AtomicUsize = AtomicUsize::new(0);

/// Body of each method that is not about references: contains panics, and forbids the code
/// of the author to call Excel meanwhile.
fn method(name: &str, body: impl FnOnce() -> Hresult) -> Hresult {
    guard(|| {
        let _scope = CallScope::leave();
        body()
    })
    .unwrap_or_else(|| {
        sys::debug_output(&format!("xllforge: panic in {name}"));
        E_UNEXPECTED
    })
}

fn trace_call(text: impl FnOnce() -> String) {
    // SAFETY: no conditions.
    trace(|| format!("[{}] {}", unsafe { GetCurrentThreadId() }, text()));
}

#[repr(C)]
struct Object<V: 'static> {
    vtable: &'static V,
    references: AtomicU32,
}

/// `AddRef` for both objects.
unsafe extern "system" fn add_ref(this: *mut c_void) -> u32 {
    // SAFETY: the caller holds a reference. Both objects start with the same two fields, and
    // the pointer to the table is not used here.
    let object = unsafe { &*this.cast::<Object<UnknownVtable>>() };
    object.references.fetch_add(1, Ordering::Relaxed) + 1
}

unsafe extern "system" fn server_release(this: *mut c_void) -> u32 {
    // SAFETY: the caller gives up a reference that it holds.
    let object = unsafe { &*this.cast::<Object<RtdServerVtable>>() };
    let left = object.references.fetch_sub(1, Ordering::AcqRel) - 1;
    if left == 0 {
        trace_call(|| "server released".into());
        guard(|| stop(this));
        // SAFETY: made with Box::into_raw in `create_instance`, and nobody has a reference.
        drop(unsafe { Box::from_raw(this.cast::<Object<RtdServerVtable>>()) });
        OUTSTANDING.fetch_sub(1, Ordering::AcqRel);
    }
    left
}

/// `QueryInterface` for an object whose only table serves all of `interfaces`.
///
/// # Safety
///
/// The arguments must be those of `QueryInterface`, for one of the two objects.
unsafe fn query(
    this: *mut c_void,
    id: *const Guid,
    object: *mut *mut c_void,
    interfaces: &[Guid],
) -> Hresult {
    if object.is_null() {
        return E_POINTER;
    }
    // SAFETY: checked above; COM requires a writable pointer.
    unsafe { *object = null_mut() };
    if id.is_null() {
        return E_POINTER;
    }
    // SAFETY: a non-null identifier is readable.
    let id = unsafe { id.read_unaligned() };
    if !interfaces.contains(&id) {
        trace_call(|| format!("QueryInterface {} refused", guid_text(id)));
        return E_NOINTERFACE;
    }
    trace_call(|| format!("QueryInterface {}", guid_text(id)));
    // SAFETY: the caller holds a reference while it calls, and gets another one.
    unsafe {
        add_ref(this);
        *object = this;
    }
    S_OK
}

unsafe extern "system" fn server_query(
    this: *mut c_void,
    id: *const Guid,
    object: *mut *mut c_void,
) -> Hresult {
    // SAFETY: forwarded to the caller.
    unsafe {
        query(
            this,
            id,
            object,
            &[IID_UNKNOWN, IID_DISPATCH, IID_RTD_SERVER],
        )
    }
}

static SERVER: RtdServerVtable = RtdServerVtable {
    dispatch: DispatchVtable {
        unknown: UnknownVtable {
            query_interface: server_query,
            add_ref,
            release: server_release,
        },
        get_type_info_count,
        get_type_info,
        get_ids_of_names,
        invoke,
    },
    server_start,
    connect_data,
    refresh_data,
    disconnect_data,
    heartbeat,
    server_terminate,
};

// Excel looks the methods up by name and calls them with `Invoke`; see docs/RTD.md.

unsafe extern "system" fn get_type_info_count(_: *mut c_void, count: *mut u32) -> Hresult {
    trace_call(|| "GetTypeInfoCount".into());
    if count.is_null() {
        return E_POINTER;
    }
    // SAFETY: COM requires a writable pointer.
    unsafe { *count = 0 };
    S_OK
}

unsafe extern "system" fn get_type_info(
    _: *mut c_void,
    _: u32,
    _: u32,
    info: *mut *mut c_void,
) -> Hresult {
    trace_call(|| "GetTypeInfo".into());
    if !info.is_null() {
        // SAFETY: COM requires a writable pointer.
        unsafe { *info = null_mut() };
    }
    E_NOTIMPL
}

/// Only methods have numbers here; names of parameters are unknown.
unsafe extern "system" fn get_ids_of_names(
    _: *mut c_void,
    _: *const Guid,
    names: *const *const u16,
    count: u32,
    _: u32,
    ids: *mut i32,
) -> Hresult {
    method("GetIDsOfNames", || {
        if names.is_null() || ids.is_null() || count == 0 {
            return E_POINTER;
        }
        // SAFETY: the caller provides `count` names, which are NUL-terminated, and as many
        // places for numbers.
        let name = unsafe {
            for i in 0..count as usize {
                ids.add(i).write(-1);
            }
            let name = names.read();
            if name.is_null() {
                return E_POINTER;
            }
            let length = (0..64).take_while(|&i| *name.add(i) != 0).count();
            String::from_utf16_lossy(std::slice::from_raw_parts(name, length))
        };
        let known = METHODS.iter().find(|(m, _)| m.eq_ignore_ascii_case(&name));
        trace_call(|| format!("GetIDsOfNames {name} -> {known:?}"));
        let Some((_, id)) = known else {
            return DISP_E_UNKNOWNNAME;
        };
        // SAFETY: as above.
        unsafe { ids.write(*id) };
        match count {
            1 => S_OK,
            _ => DISP_E_UNKNOWNNAME,
        }
    })
}

/// Unpacks the arguments and calls the method in the table.
unsafe extern "system" fn invoke(
    this: *mut c_void,
    id: i32,
    _: *const Guid,
    _: u32,
    _: u16,
    arguments: *mut Arguments,
    result: *mut Variant,
    _: *mut c_void,
    _: *mut u32,
) -> Hresult {
    let mut answer = variant(Ok(XlValue::Nil));
    let status = method("Invoke", || {
        let arguments: &[Variant] = if arguments.is_null() {
            &[]
        } else {
            // SAFETY: a non-null pointer refers to a valid structure during the call.
            let Arguments {
                values,
                count,
                named,
                ..
            } = unsafe { arguments.read() };
            if named != 0 {
                return DISP_E_NONAMEDARGS;
            }
            match count {
                0 => &[],
                // SAFETY: it says how many values there are.
                _ => unsafe { std::slice::from_raw_parts(values, count as usize) },
            }
        };
        let types = || arguments.iter().rev().map(|a| a.vt).collect::<Vec<_>>();
        trace_call(|| format!("Invoke {id} with {:x?}", types()));
        let make = |vt, scode| Variant {
            vt,
            reserved: [0; 3],
            data: VariantData { scode },
        };
        let mut number = 0;
        // SAFETY: the arguments are valid variants, whose types are checked. `this` and what
        // they point to stay valid during the call. A result belongs to the caller.
        unsafe {
            match (id, arguments) {
                (10, [event]) => {
                    let event = match update_event(event) {
                        Ok(event) => event,
                        Err(status) => return status,
                    };
                    let status = server_start(this, event, &mut number);
                    ((*(*event).vtable).dispatch.unknown.release)(event.cast());
                    answer = make(VT_I4, number);
                    status
                }
                (11, [get_new_values, strings, topic]) => {
                    let (Some(topic), Some(mut strings)) = (integer(topic), array(strings)) else {
                        return DISP_E_TYPEMISMATCH;
                    };
                    let get_new_values = match get_new_values.vt {
                        vt if vt == VT_BOOL | VT_BYREF => get_new_values.data.pointer,
                        _ => null_mut(),
                    };
                    connect_data(
                        this,
                        topic,
                        &mut strings,
                        get_new_values.cast(),
                        &mut answer,
                    )
                }
                (12, [count]) => {
                    if count.vt != VT_I4 | VT_BYREF {
                        return DISP_E_TYPEMISMATCH;
                    }
                    let mut pointer = null_mut();
                    let status = refresh_data(this, count.data.pointer.cast(), &mut pointer);
                    if status == S_OK {
                        answer.vt = VT_ARRAY | VT_VARIANT;
                        answer.data.pointer = pointer;
                    }
                    status
                }
                (13, [topic]) => match integer(topic) {
                    Some(topic) => disconnect_data(this, topic),
                    None => DISP_E_TYPEMISMATCH,
                },
                (14, []) => {
                    let status = heartbeat(this, &mut number);
                    answer = make(VT_I4, number);
                    status
                }
                (15, []) => server_terminate(this),
                (10..=15, _) => DISP_E_BADPARAMCOUNT,
                _ => DISP_E_MEMBERNOTFOUND,
            }
        }
    });
    // SAFETY: a non-null pointer has space for the result, which the caller then owns.
    unsafe {
        if result.is_null() {
            VariantClear(&mut answer);
        } else {
            result.write(answer);
        }
    }
    status
}

/// # Safety
///
/// The argument must be valid.
unsafe fn integer(argument: &Variant) -> Option<i32> {
    // SAFETY: the type says which member is used.
    unsafe {
        match argument.vt {
            VT_I4 => Some(argument.data.scode),
            vt if vt == VT_I4 | VT_BYREF => Some(*argument.data.pointer.cast()),
            _ => None,
        }
    }
}

/// # Safety
///
/// The argument must be valid.
unsafe fn array(argument: &Variant) -> Option<*mut c_void> {
    const ARRAY: u16 = VT_ARRAY | VT_VARIANT;
    // SAFETY: the type says which member is used.
    unsafe {
        match argument.vt {
            ARRAY => Some(argument.data.pointer),
            vt if vt == ARRAY | VT_BYREF => Some(*argument.data.pointer.cast()),
            _ => None,
        }
    }
}

/// Excel's object with a reference that the caller must release.
///
/// # Safety
///
/// The argument must be valid.
unsafe fn update_event(argument: &Variant) -> Result<*mut UpdateEvent, Hresult> {
    // SAFETY: the type says which member is used, and that it is an object if it is not null.
    unsafe {
        let object = match argument.vt & !VT_BYREF {
            VT_DISPATCH | VT_UNKNOWN if argument.vt & VT_BYREF != 0 => {
                *argument.data.pointer.cast::<*mut c_void>()
            }
            VT_DISPATCH | VT_UNKNOWN => argument.data.pointer,
            _ => return Err(DISP_E_TYPEMISMATCH),
        };
        if object.is_null() {
            return Err(E_POINTER);
        }
        let vtable = object.cast::<*const UnknownVtable>().read();
        let mut event = null_mut();
        match ((*vtable).query_interface)(object, &IID_UPDATE_EVENT, &mut event) {
            S_OK => Ok(event.cast()),
            status => Err(status),
        }
    }
}

/// What exists between `ServerStart` and `ServerTerminate`.
struct Active {
    /// Address of the started server.
    server: usize,
    /// We own one reference. Only used on the main thread.
    event: *mut UpdateEvent,
    window: Handle,
}

// SAFETY: the pointers are only followed on the main thread, on which COM calls the server and
// Windows the window. The mutex is there because statics need it.
unsafe impl Send for Active {}

static ACTIVE: Mutex<Option<Active>> = Mutex::new(None);
/// The window of `ACTIVE`, for other threads. Null if there is none.
static WINDOW: AtomicPtr<c_void> = AtomicPtr::new(null_mut());

unsafe extern "system" fn server_start(
    this: *mut c_void,
    event: *mut UpdateEvent,
    result: *mut i32,
) -> Hresult {
    method("ServerStart", || {
        if event.is_null() || result.is_null() {
            return E_POINTER;
        }
        // SAFETY: COM requires a writable pointer. 0 means failure.
        unsafe { *result = 0 };
        // Only Excel starts it, and only once. Another program could create a second one.
        if lock(&ACTIVE).is_some() || current().is_none() {
            return E_FAIL;
        }
        let window = create_window();
        if window.is_null() {
            sys::debug_output("xllforge: cannot create the message window");
            return E_FAIL;
        }
        // SAFETY: Excel passes a live object. We keep it, so we need a reference.
        unsafe { ((*(*event).vtable).dispatch.unknown.add_ref)(event.cast()) };
        *lock(&ACTIVE) = Some(Active {
            server: this as usize,
            event,
            window,
        });
        WINDOW.store(window, Ordering::Release);
        // SAFETY: as above.
        unsafe { *result = 1 };
        trace_call(|| "ServerStart".into());
        S_OK
    })
}

/// Undoes `server_start` if `server` is the one that was started.
fn stop(server: *mut c_void) {
    let active = {
        let mut active = lock(&ACTIVE);
        match &*active {
            Some(a) if a.server == server as usize => active.take(),
            _ => return,
        }
    };
    if let Some(hub) = current() {
        hub.disconnect_all();
    }
    if let Some(Active { event, window, .. }) = active {
        WINDOW.store(null_mut(), Ordering::Release);
        destroy_window(window);
        // SAFETY: our reference from `server_start`, which is not used again.
        unsafe { ((*(*event).vtable).dispatch.unknown.release)(event.cast()) };
    }
}

unsafe extern "system" fn connect_data(
    _: *mut c_void,
    number: i32,
    strings: *mut *mut c_void,
    get_new_values: *mut i16,
    result: *mut Variant,
) -> Hresult {
    method("ConnectData", || {
        if strings.is_null() || result.is_null() {
            return E_POINTER;
        }
        // SAFETY: Excel passes a pointer to an array that lives during the call.
        let strings = unsafe { read_strings(*strings) };
        // SAFETY: a non-null pointer to a flag is readable and writable. Setting it says that
        // the cell shall show our value instead of the one saved in the workbook.
        let wanted = (!get_new_values.is_null()).then(|| unsafe { get_new_values.replace(-1) });
        let value = match (&strings, current()) {
            (Some(strings), Some(hub)) => hub.connect(number, strings.clone()),
            (None, _) => Err("Excel passed a topic that is not text".into()),
            // The add-in is being closed.
            (_, None) => Err(XlError::NA.into()),
        };
        trace_call(|| format!("ConnectData {number} {strings:?} new={wanted:?} -> {value:?}"));
        // SAFETY: Excel provides space for the result.
        unsafe { result.write(variant(value)) };
        S_OK
    })
}

unsafe extern "system" fn refresh_data(
    _: *mut c_void,
    count: *mut i32,
    result: *mut *mut c_void,
) -> Hresult {
    method("RefreshData", || {
        if count.is_null() || result.is_null() {
            return E_POINTER;
        }
        let values = current().map_or(Vec::new(), |hub| hub.refresh());
        trace_call(|| format!("RefreshData {}", values.len()));
        // The number of topics is far below the limits of both types.
        let length = values.len() as u32;
        // SAFETY: both pointers are writable, and the array is given to Excel.
        unsafe {
            *count = 0;
            *result = refresh_array(values);
            if (*result).is_null() {
                return E_OUTOFMEMORY;
            }
            *count = length as i32;
        }
        S_OK
    })
}

unsafe extern "system" fn disconnect_data(_: *mut c_void, number: i32) -> Hresult {
    method("DisconnectData", || {
        trace_call(|| format!("DisconnectData {number}"));
        if let Some(hub) = current() {
            hub.disconnect(number);
        }
        S_OK
    })
}

unsafe extern "system" fn heartbeat(_: *mut c_void, result: *mut i32) -> Hresult {
    trace_call(|| "Heartbeat".into());
    if result.is_null() {
        return E_POINTER;
    }
    // SAFETY: COM requires a writable pointer. 1 means that the server is alive.
    unsafe { *result = 1 };
    S_OK
}

unsafe extern "system" fn server_terminate(this: *mut c_void) -> Hresult {
    method("ServerTerminate", || {
        trace_call(|| "ServerTerminate".into());
        stop(this);
        S_OK
    })
}

// ---------------------------------------------------------------------------
// The class object. There is one, which is never freed.

static FACTORY_VTABLE: ClassFactoryVtable = ClassFactoryVtable {
    unknown: UnknownVtable {
        query_interface: factory_query,
        add_ref: factory_add_ref,
        release: factory_release,
    },
    create_instance,
    lock_server,
};
static FACTORY: Object<ClassFactoryVtable> = Object {
    vtable: &FACTORY_VTABLE,
    references: AtomicU32::new(0),
};

unsafe extern "system" fn factory_query(
    this: *mut c_void,
    id: *const Guid,
    object: *mut *mut c_void,
) -> Hresult {
    // SAFETY: forwarded to the caller.
    let result = unsafe { query(this, id, object, &[IID_UNKNOWN, IID_CLASS_FACTORY]) };
    if result == S_OK {
        OUTSTANDING.fetch_add(1, Ordering::AcqRel);
    }
    result
}

unsafe extern "system" fn factory_add_ref(this: *mut c_void) -> u32 {
    OUTSTANDING.fetch_add(1, Ordering::AcqRel);
    // SAFETY: forwarded to the caller.
    unsafe { add_ref(this) }
}

unsafe extern "system" fn factory_release(_: *mut c_void) -> u32 {
    let left = FACTORY.references.fetch_sub(1, Ordering::AcqRel) - 1;
    OUTSTANDING.fetch_sub(1, Ordering::AcqRel);
    left
}

unsafe extern "system" fn create_instance(
    _: *mut c_void,
    outer: *mut c_void,
    id: *const Guid,
    object: *mut *mut c_void,
) -> Hresult {
    method("CreateInstance", || {
        if object.is_null() {
            return E_POINTER;
        }
        // SAFETY: COM requires a writable pointer.
        unsafe { *object = null_mut() };
        if !outer.is_null() {
            return CLASS_E_NOAGGREGATION;
        }
        trace_call(|| "CreateInstance".into());
        OUTSTANDING.fetch_add(1, Ordering::AcqRel);
        let server = Box::into_raw(Box::new(Object {
            vtable: &SERVER,
            references: AtomicU32::new(1),
        }));
        // SAFETY: the new object is live. Our own reference is given up afterwards, which frees
        // it if the interface is not supported.
        unsafe {
            let result = server_query(server.cast(), id, object);
            server_release(server.cast());
            result
        }
    })
}

unsafe extern "system" fn lock_server(_: *mut c_void, lock: i32) -> Hresult {
    if lock != 0 {
        OUTSTANDING.fetch_add(1, Ordering::AcqRel);
    } else {
        OUTSTANDING.fetch_sub(1, Ordering::AcqRel);
    }
    S_OK
}

// ---------------------------------------------------------------------------
// Values

/// The texts of a topic; `None` if it is anything but a list of texts.
///
/// # Safety
///
/// `array` must be null or a valid `SAFEARRAY` that nobody changes meanwhile.
unsafe fn read_strings(array: *mut c_void) -> Option<Vec<String>> {
    if array.is_null() {
        return None;
    }
    let (mut lower, mut upper, mut vt, mut data) = (0, 0, 0, null_mut());
    // SAFETY: the array is valid, and all results are live locals.
    unsafe {
        if SafeArrayGetDim(array) != 1
            || SafeArrayGetVartype(array, &mut vt) != S_OK
            || vt != VT_VARIANT
            || SafeArrayGetLBound(array, 1, &mut lower) != S_OK
            || SafeArrayGetUBound(array, 1, &mut upper) != S_OK
            || SafeArrayAccessData(array, &mut data) != S_OK
        {
            return None;
        }
    }
    let count = usize::try_from(i64::from(upper) - i64::from(lower) + 1).unwrap_or(0);
    let read = |i| {
        // SAFETY: the array has `count` variants, and is locked.
        let Variant { vt, data, .. } = unsafe { data.cast::<Variant>().add(i).read() };
        if vt != VT_BSTR {
            return None;
        }
        // SAFETY: the type says which member is used. Null is an empty text.
        let text = unsafe { data.bstr };
        if text.is_null() {
            return Some(String::new());
        }
        // SAFETY: a BSTR knows its length and is valid as long as its variant.
        let units = unsafe { std::slice::from_raw_parts(text, SysStringLen(text) as usize) };
        Some(String::from_utf16_lossy(units))
    };
    let strings = (0..count).map(read).collect();
    // SAFETY: undoes SafeArrayAccessData.
    unsafe { SafeArrayUnaccessData(array) };
    strings
}

/// The caller owns the text in it, if there is one.
fn variant(value: Value) -> Variant {
    let make = |vt, data| Variant {
        vt,
        reserved: [0; 3],
        data,
    };
    let number = |number| make(VT_R8, VariantData { number });
    let error = |error: XlError| {
        // What CVErr makes in VBA.
        let scode = 0x800A_07D0_u32 as i32 + error.code();
        make(VT_ERROR, VariantData { scode })
    };
    match value {
        Ok(XlValue::Num(n)) => number(n),
        Ok(XlValue::Int(i)) => number(f64::from(i)),
        Ok(XlValue::Bool(b)) => make(
            VT_BOOL,
            VariantData {
                boolean: -i16::from(b),
            },
        ),
        Ok(XlValue::Str(text)) => {
            let mut units: Vec<u16> = text.encode_utf16().collect();
            units.truncate(crate::MAX_STR_UNITS);
            // SAFETY: the pointer and the length belong together. Null is an empty text.
            let bstr = unsafe { SysAllocStringLen(units.as_ptr(), units.len() as u32) };
            make(VT_BSTR, VariantData { bstr })
        }
        Ok(XlValue::Err(e)) => error(e),
        Err(failure) => error(failure.error()),
        Ok(XlValue::Nil | XlValue::Missing | XlValue::Multi(_)) => make(
            VT_EMPTY,
            VariantData {
                record: [null_mut(); 2],
            },
        ),
    }
}

/// Two rows, the numbers of the topics and their values, with one column for each topic. Null if
/// there is no memory. The caller owns the array.
fn refresh_array(values: Vec<(i32, Value)>) -> *mut c_void {
    let bounds = [
        Bound { count: 2, lower: 0 },
        Bound {
            count: values.len() as u32,
            lower: 0,
        },
    ];
    let mut data = null_mut();
    // SAFETY: there are two bounds. The new array is destroyed if it cannot be used.
    let array = unsafe {
        let array = SafeArrayCreate(VT_VARIANT, 2, bounds.as_ptr());
        if array.is_null() {
            return array;
        }
        if SafeArrayAccessData(array, &mut data) != S_OK {
            SafeArrayDestroy(array);
            return null_mut();
        }
        array
    };
    let cells = data.cast::<Variant>();
    for (i, (number, value)) in values.into_iter().enumerate() {
        let number = variant(Ok(XlValue::Int(number)));
        // SAFETY: the first dimension varies fastest, so a column has two neighbours. The
        // array was created empty, so nothing is overwritten.
        unsafe {
            cells.add(2 * i).write(number);
            cells.add(2 * i + 1).write(variant(value));
        }
    }
    // SAFETY: undoes SafeArrayAccessData.
    unsafe { SafeArrayUnaccessData(array) };
    array
}

// ---------------------------------------------------------------------------
// The message window. It lets any thread wake up the main thread, which may call Excel.

const MESSAGE_NEWS: u32 = 0x8000; // WM_APP
const MESSAGE_TIMER: u32 = 0x0113; // WM_TIMER
/// Excel is notified again if it has not fetched the values after this time.
const REPEAT_MILLISECONDS: u32 = 1000;

fn window_class() -> Vec<u16> {
    wide("xllforge real-time data")
}

/// Null on failure.
fn create_window() -> Handle {
    const MESSAGE_ONLY: isize = -3;
    let name = window_class();
    let class = WindowClass {
        size: size_of::<WindowClass>() as u32,
        style: 0,
        procedure: window_procedure,
        class_extra: 0,
        window_extra: 0,
        instance: module(),
        icon: null_mut(),
        cursor: null_mut(),
        background: null_mut(),
        menu: null(),
        name: name.as_ptr(),
        small_icon: null_mut(),
    };
    // SAFETY: the class and its name are valid during the calls. The class belongs to this
    // module, and `destroy_window` removes both.
    unsafe {
        RegisterClassExW(&class);
        CreateWindowExW(
            0,
            name.as_ptr(),
            null(),
            0,
            0,
            0,
            0,
            0,
            MESSAGE_ONLY as Handle,
            null_mut(),
            class.instance,
            null(),
        )
    }
}

fn destroy_window(window: Handle) {
    // SAFETY: called on the thread that created the window, which is not used again.
    unsafe {
        DestroyWindow(window);
        UnregisterClassW(window_class().as_ptr(), module());
    }
}

unsafe extern "system" fn window_procedure(
    window: Handle,
    message: u32,
    w: usize,
    l: isize,
) -> isize {
    if message != MESSAGE_NEWS && message != MESSAGE_TIMER {
        // SAFETY: the arguments are those that Windows passed.
        return unsafe { DefWindowProcW(window, message, w, l) };
    }
    guard(|| {
        let _scope = CallScope::leave();
        notify(window);
    });
    0
}

/// Runs on the main thread.
fn notify(window: Handle) {
    if !current().is_some_and(|hub| hub.has_news()) {
        // SAFETY: the window is live while it handles a message.
        unsafe { KillTimer(window, 1) };
        return;
    }
    let event = match &*lock(&ACTIVE) {
        Some(active) => active.event,
        None => return,
    };
    // SAFETY: `ACTIVE` owns a reference. We take another one, in case Excel ends the server
    // during the call.
    unsafe {
        SetTimer(window, 1, REPEAT_MILLISECONDS, null());
        let vtable = &*(*event).vtable;
        (vtable.dispatch.unknown.add_ref)(event.cast());
        let result = (vtable.update_notify)(event);
        trace_call(|| format!("UpdateNotify -> {result:#x}"));
        (vtable.dispatch.unknown.release)(event.cast());
    }
}

pub(super) fn post() -> bool {
    let window = WINDOW.load(Ordering::Acquire);
    // SAFETY: any thread may post. If the window has just been destroyed, this fails.
    !window.is_null() && unsafe { PostMessageW(window, MESSAGE_NEWS, 0, 0) } != 0
}

// ---------------------------------------------------------------------------
// Registration

const INPROC_SERVER: u32 = 1;
const MULTIPLE_USE: u32 = 1;
const CURRENT_USER: Handle = 0x8000_0001_u32 as i32 as isize as Handle;
/// Name of a value that marks the key as ours. It holds the path of the add-in.
const OWNER: &str = "xllforge";

struct Registration {
    prog_id: String,
    class: Guid,
    cookie: u32,
    /// Exists as long as any process uses the ProgID.
    in_use: usize,
    module: Option<sys::ModuleReference>,
}

static REGISTRATION: Mutex<Result<Registration, &'static str>> =
    Mutex::new(Err("the real-time data server is closed"));

pub(super) fn open(package: &str) {
    let result = register(package);
    if let Err(problem) = &result {
        sys::debug_output(&format!("xllforge: no real-time data: {problem}"));
    }
    *lock(&REGISTRATION) = result;
}

fn register(package: &str) -> Result<Registration, &'static str> {
    // Another copy of the add-in in this process keeps its own server.
    let free = |copy: &u32| !class_exists(&class_id(&prog_id(package, *copy)));
    let copy = (0..100).find(free).ok_or("too many copies of the add-in")?;
    let prog_id = prog_id(package, copy);
    let class = class_id(&prog_id);
    let factory = (&raw const FACTORY).cast_mut().cast::<c_void>();
    let mut cookie = 0;
    // SAFETY: the class object is a static. The code stays in memory, because `close` revokes
    // it. This fails if COM is not running, as in the tools that only read descriptions; then
    // nothing is written to the registry.
    let result =
        unsafe { CoRegisterClassObject(&class, factory, INPROC_SERVER, MULTIPLE_USE, &mut cookie) };
    if result != S_OK {
        return Err("COM is not available");
    }
    let name = wide(&format!("Local\\xllforge-rtd-{prog_id}"));
    // SAFETY: the name is NUL-terminated.
    let in_use = unsafe { CreateMutexW(null(), 0, name.as_ptr()) } as usize;
    let registration = Registration {
        prog_id,
        class,
        cookie,
        in_use,
        module: sys::ModuleReference::new(),
    };
    // Tried again, and reported, when a cell needs it.
    let _ = write_registry(&registration);
    Ok(registration)
}

fn class_exists(class: &Guid) -> bool {
    let mut object: *mut c_void = null_mut();
    // SAFETY: all pointers are live. A class object that we get is released.
    unsafe {
        let result = CoGetClassObject(class, INPROC_SERVER, null_mut(), &IID_UNKNOWN, &mut object);
        if result != S_OK || object.is_null() {
            return false;
        }
        let vtable = object.cast::<*const UnknownVtable>().read();
        ((*vtable).release)(object);
    }
    true
}

pub(super) fn prepare() -> Result<String, XlFailure> {
    let registration = lock(&REGISTRATION);
    let registration = registration.as_ref().map_err(|problem| *problem)?;
    // Excel needs the registry only to create the server. Another Excel may have removed
    // the entry when it closed.
    if lock(&ACTIVE).is_none() {
        write_registry(registration)?;
    }
    Ok(registration.prog_id.clone())
}

/// The entries of the ProgID and of the class.
fn key_paths(registration: &Registration) -> [String; 2] {
    [
        format!("Software\\Classes\\{}", registration.prog_id),
        format!("{CLASSES}\\{}", guid_text(registration.class)),
    ]
}

/// In a 32-bit process, Windows redirects this to the part for 32-bit programs.
const CLASSES: &str = "Software\\Classes\\CLSID";

/// Excel looks for the ProgID, then for the class, and creates it only if the latter has an entry
/// for an in-process server. The entry has no content, because Windows uses our class object
/// and must never load the add-in by itself. The keys are volatile: if Excel crashes, they
/// disappear when the user signs out.
fn write_registry(registration: &Registration) -> Result<(), XlFailure> {
    let [prog_id, class] = key_paths(registration);
    if is_foreign(&prog_id) {
        return Err(format!(
            "the name {} in the registry belongs to another program",
            registration.prog_id
        )
        .into());
    }
    let owner = module_path();
    let write = || {
        // A missing parent must not become volatile, or other programs could not use it.
        create_key(CLASSES, false)?;
        write_value(&class, OWNER, &owner)?;
        write_value(&format!("{class}\\InprocServer32"), "", "")?;
        write_value(&prog_id, OWNER, &owner)?;
        write_value(
            &format!("{prog_id}\\CLSID"),
            "",
            &guid_text(registration.class),
        )
    };
    write().map_err(|status| {
        format!("cannot register the real-time data server (Windows error {status})").into()
    })
}

fn module_path() -> String {
    let mut path = vec![0; 32_768];
    // SAFETY: the buffer has the given size.
    let length = unsafe { GetModuleFileNameW(module(), path.as_mut_ptr(), path.len() as u32) };
    String::from_utf16_lossy(&path[..length as usize])
}

/// Whether the key exists without our mark.
fn is_foreign(path: &str) -> bool {
    const ANY_TYPE: u32 = 0xFFFF;
    let exists = |path: &str, name: &str| {
        let (path, name) = (wide(path), wide(name));
        // SAFETY: the texts are NUL-terminated, and all results may be null.
        let status = unsafe {
            RegGetValueW(
                CURRENT_USER,
                path.as_ptr(),
                name.as_ptr(),
                ANY_TYPE,
                null_mut(),
                null_mut(),
                null_mut(),
            )
        };
        status == 0
    };
    exists(&format!("{path}\\CLSID"), "") && !exists(path, OWNER)
}

/// Opens or creates a key. The caller must close it.
fn open_key(path: &str, volatile: bool) -> Result<Handle, i32> {
    const SET_VALUE: u32 = 2;
    let path = wide(path);
    let mut key = null_mut();
    // SAFETY: the path is NUL-terminated, and the result a live local.
    let status = unsafe {
        RegCreateKeyExW(
            CURRENT_USER,
            path.as_ptr(),
            0,
            null(),
            u32::from(volatile),
            SET_VALUE,
            null(),
            &mut key,
            null_mut(),
        )
    };
    match status {
        0 => Ok(key),
        status => Err(status),
    }
}

fn create_key(path: &str, volatile: bool) -> Result<(), i32> {
    let key = open_key(path, volatile)?;
    // SAFETY: the key was just opened.
    unsafe { RegCloseKey(key) };
    Ok(())
}

fn write_value(path: &str, name: &str, value: &str) -> Result<(), i32> {
    const TEXT: u32 = 1;
    let key = open_key(path, true)?;
    let (name, value) = (wide(name), wide(value));
    let size = (value.len() * 2) as u32;
    // SAFETY: the texts are NUL-terminated and live, the size is that of the value, and the key
    // is closed once.
    let status = unsafe {
        let status = RegSetValueExW(key, name.as_ptr(), 0, TEXT, value.as_ptr().cast(), size);
        RegCloseKey(key);
        status
    };
    match status {
        0 => Ok(()),
        status => Err(status),
    }
}

fn unregister(registration: &Registration) {
    const SYNCHRONIZE: u32 = 0x0010_0000;
    let name = wide(&format!("Local\\xllforge-rtd-{}", registration.prog_id));
    let [prog_id, class] = key_paths(registration);
    // SAFETY: the cookie and the handle come from `register` and are used once, on the same
    // thread. The texts are NUL-terminated.
    unsafe {
        CoRevokeClassObject(registration.cookie);
        CloseHandle(registration.in_use as Handle);
        let other = OpenMutexW(SYNCHRONIZE, 0, name.as_ptr());
        if !other.is_null() {
            // Another Excel uses the same entry.
            CloseHandle(other);
        } else if !is_foreign(&prog_id) {
            RegDeleteTreeW(CURRENT_USER, wide(&prog_id).as_ptr());
            RegDeleteTreeW(CURRENT_USER, wide(&class).as_ptr());
        }
    }
}

pub(super) fn close(hub: &Arc<Hub>, timeout: Duration) {
    hub.disconnect_all();
    let registration = std::mem::replace(
        &mut *lock(&REGISTRATION),
        Err("the real-time data server is closed"),
    );
    if let Ok(registration) = &registration {
        unregister(registration);
    }
    let event = lock(&ACTIVE).as_ref().map(|active| active.event);
    if let Some(event) = event {
        // Excel still has cells with topics. This asks it to let go of the server.
        // SAFETY: as in `notify`.
        unsafe {
            let vtable = &*(*event).vtable;
            (vtable.dispatch.unknown.add_ref)(event.cast());
            let result = (vtable.disconnect)(event);
            trace_call(|| format!("Disconnect -> {result:#x}"));
            (vtable.dispatch.unknown.release)(event.cast());
        }
    }
    let threads_ended = hub.wait_for_threads(timeout);
    let objects = OUTSTANDING.load(Ordering::Acquire);
    trace_call(|| format!("closed, threads ended: {threads_ended}, objects: {objects}"));
    if threads_ended && objects == 0 && lock(&ACTIVE).is_none() {
        if let Some(module) = registration.ok().and_then(|r| r.module) {
            // SAFETY: Excel has its own reference while it calls xlAutoClose. No thread,
            // window or object needs the code any more.
            unsafe { module.release() };
        }
    } else {
        sys::debug_output("xllforge: real-time data is still in use; the add-in stays in memory");
    }
}
