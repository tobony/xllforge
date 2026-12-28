//! Windows-only part: loading the add-in and the exported callback.

use crate::abi::Xloper12;
use crate::cli::Cli;
use crate::host::{self, lock, Host};
use std::ffi::{c_char, c_void, CString};
use std::sync::{Mutex, OnceLock};

// build.rs only knows how to export the callback with the MSVC linker.
#[cfg(not(target_env = "msvc"))]
compile_error!("xll-mock-host supports only the MSVC targets");

#[link(name = "kernel32")]
unsafe extern "system" {
    fn LoadLibraryW(name: *const u16) -> *mut c_void;
    fn GetProcAddress(module: *mut c_void, name: *const c_char) -> *const c_void;
    fn FreeLibrary(module: *mut c_void) -> i32;
}

static HOST: OnceLock<Mutex<Host>> = OnceLock::new();

/// The callback add-ins look up in the host executable (exported by build.rs).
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

pub fn run(cli: &Cli) -> Result<bool, String> {
    let path = std::path::absolute(&cli.xll).map_err(|e| format!("{}: {e}", cli.xll))?;
    let path = path.to_str().ok_or("the XLL path is not valid Unicode")?;
    let wide: Vec<u16> = path.encode_utf16().chain([0]).collect();
    // SAFETY: `wide` is NUL-terminated and outlives the call.
    let module = unsafe { LoadLibraryW(wide.as_ptr()) } as usize;
    if module == 0 {
        let e = std::io::Error::last_os_error();
        return Err(format!("LoadLibraryW failed for {path}: {e}"));
    }
    let host = HOST.get_or_init(|| {
        Mutex::new(Host::new(
            path.into(),
            Box::new(move |name| export(module, name)),
            Box::new(|line| println!("{line}")),
        ))
    });

    let auto = |name: &str, event: &str| match call_auto(module, name) {
        Ok(result) => {
            let mut host = lock(host);
            host.emit(event, &format!(",\"result\":{result}"));
            if result != 1 {
                host.error(&format!("{name} returned {result}"));
            }
        }
        Err(e) => lock(host).error(&e),
    };
    auto("xlAutoOpen", "open");
    for (name, args) in &cli.calls {
        // SAFETY: the add-in registered the type text for its own export.
        if let Err(e) = unsafe { host::call_function(host, name, args) } {
            lock(host).error(&e);
        }
    }
    if cli.close {
        auto("xlAutoClose", "close");
        // SAFETY: nothing calls into the add-in after this point.
        unsafe { FreeLibrary(module as *mut c_void) };
    }
    let mut host = lock(host);
    host.report_leaks();
    Ok(!host.failed())
}
