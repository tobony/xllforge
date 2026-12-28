//! Windows-only part: loading the add-in and the exported callback.

use crate::abi::Xloper12;
use crate::host::{self, lock, Host, Sink};
use crate::value::Value;
use std::ffi::{c_char, c_void, CString};
use std::sync::{Mutex, OnceLock};
use std::time::Duration;

#[link(name = "kernel32")]
unsafe extern "system" {
    fn LoadLibraryW(name: *const u16) -> *mut c_void;
    fn GetProcAddress(module: *mut c_void, name: *const c_char) -> *const c_void;
    fn FreeLibrary(module: *mut c_void) -> i32;
    fn GetModuleHandleW(name: *const u16) -> *mut c_void;
}

static HOST: OnceLock<Mutex<Host>> = OnceLock::new();

/// The callback add-ins look up in the executable; see [`crate::export_callback`].
///
/// # Safety
/// Called by the add-in under the rules of the Excel C API.
#[no_mangle]
#[allow(non_snake_case)]
pub unsafe extern "system" fn MdCallBack12(
    xlfn: i32,
    count: i32,
    args: *const *mut Xloper12,
    res: *mut Xloper12,
) -> i32 {
    match HOST.get() {
        // SAFETY: forwarded from the caller.
        Some(host) => unsafe { host::callback(host, xlfn, count, args, res) },
        None => crate::abi::XLRET_FAILED,
    }
}

fn export(module: usize, name: &str) -> Option<usize> {
    let name = CString::new(name).ok()?;
    // SAFETY: `module` is a loaded library and `name` is NUL-terminated.
    let address = unsafe { GetProcAddress(module as *mut c_void, name.as_ptr()) };
    (!address.is_null()).then_some(address as usize)
}

/// Calls an `int xlAuto...(void)` entry point.
fn call_auto(module: usize, name: &str) -> Result<i32, String> {
    let address = export(module, name).ok_or_else(|| format!("{name} is not exported"))?;
    // SAFETY: xlAutoOpen and xlAutoClose have this signature by the XLL interface.
    let f = unsafe {
        std::mem::transmute::<*const c_void, unsafe extern "system" fn() -> i32>(
            address as *const c_void,
        )
    };
    // SAFETY: as above, and HOST is set, so callbacks work.
    Ok(unsafe { f() })
}

/// A loaded add-in. Everything that happens is reported as JSON lines to the sink, and
/// failures make [`AddIn::finish`] return false.
pub struct AddIn {
    path: Vec<u16>,
    module: usize,
    host: &'static Mutex<Host>,
}

impl AddIn {
    /// Loads the XLL, which runs its code in this process. Only one per process.
    pub fn load(xll: &str, sink: Sink) -> Result<Self, String> {
        let path = std::path::absolute(xll).map_err(|e| format!("{xll}: {e}"))?;
        let path = path.to_str().ok_or("the XLL path is not valid Unicode")?;
        let wide: Vec<u16> = path.encode_utf16().chain([0]).collect();
        // SAFETY: `wide` is NUL-terminated and outlives the call.
        let module = unsafe { LoadLibraryW(wide.as_ptr()) } as usize;
        if module == 0 {
            let e = std::io::Error::last_os_error();
            return Err(format!("LoadLibraryW failed for {path}: {e}"));
        }
        let resolve = Box::new(move |name: &str| export(module, name));
        HOST.set(Mutex::new(Host::new(path.into(), resolve, sink)))
            .map_err(|_| "this process has already loaded an add-in")?;
        let host = HOST.get().ok_or("no host")?;
        Ok(Self {
            path: wide,
            module,
            host,
        })
    }

    fn auto(&self, name: &str, event: &str) {
        let result = call_auto(self.module, name);
        let mut host = lock(self.host);
        match result {
            Ok(result) => {
                host.emit(event, &format!(",\"result\":{result}"));
                if result != 1 {
                    host.error(&format!("{name} returned {result}"));
                }
            }
            Err(e) => host.error(&e),
        }
    }

    pub fn open(&self) {
        self.auto("xlAutoOpen", "open");
    }

    pub fn call(&self, name: &str, args: &[Value]) {
        // SAFETY: the add-in registered the type text for its own export.
        if let Err(e) = unsafe { host::call_function(self.host, name, args) } {
            lock(self.host).error(&e);
        }
    }

    fn report(&self, result: Result<(), String>) {
        if let Err(e) = result {
            lock(self.host).error(&e);
        }
    }

    /// Waits until all asynchronous calls have their results.
    pub fn wait(&self, timeout: Duration) {
        // SAFETY: the add-in registered its own handlers.
        self.report(unsafe { host::wait(self.host, timeout) });
    }

    /// Interrupts the calculation.
    pub fn cancel(&self) {
        // SAFETY: as above.
        unsafe { host::cancel(self.host) };
    }

    /// Calls a thread-safe function many times from several threads at once.
    pub fn stress(
        &self,
        threads: usize,
        count: usize,
        name: &str,
        args: &[Value],
        timeout: Duration,
    ) {
        // SAFETY: the add-in registered the type text for its own export.
        self.report(unsafe { host::stress(self.host, threads, count, name, args, timeout) });
    }

    /// Reports leaks and returns whether everything succeeded.
    pub fn finish(self, close: bool) -> bool {
        if close {
            self.auto("xlAutoClose", "close");
            lock(self.host).set_closed();
            // SAFETY: nothing calls into the add-in after this point.
            unsafe { FreeLibrary(self.module as *mut c_void) };
            // SAFETY: the path is NUL-terminated.
            let loaded = !unsafe { GetModuleHandleW(self.path.as_ptr()) }.is_null();
            lock(self.host).emit("unload", &format!(",\"loaded\":{loaded}"));
        }
        let mut host = lock(self.host);
        host.report_leaks();
        !host.failed()
    }
}
