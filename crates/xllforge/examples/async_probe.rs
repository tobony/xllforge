//! Measures how Excel treats asynchronous functions and calculation events, without the
//! runtime of the `async` feature. Not an example to copy.
//! tests/excel-probe/async.ps1 runs it; docs/ASYNC.md records the findings.
//!
//! Every step is written to %TEMP%\xllforge-async-probe.log with the time and the thread.

#![deny(unsafe_op_in_unsafe_fn)]
#![allow(non_snake_case)]
// Only Excel calls the exported functions.
#![allow(clippy::not_unsafe_ptr_arg_deref)]

use std::io::Write;
use std::sync::atomic::{AtomicBool, Ordering};
use std::sync::OnceLock;
use std::time::{Duration, Instant};

use xllforge::{addin, boundary, export_fn, FunctionSpec, XlRef, XlValue, LPXLOPER12, XLOPER12};
use xllforge_sys as sys;

#[cfg(windows)]
#[link(name = "kernel32")]
extern "system" {
    fn GetCurrentThreadId() -> u32;
    fn GetModuleHandleExW(
        flags: u32,
        address: *const u16,
        module: *mut *mut std::ffi::c_void,
    ) -> i32;
}

fn thread() -> u32 {
    // SAFETY: no preconditions.
    #[cfg(windows)]
    return unsafe { GetCurrentThreadId() };
    #[cfg(not(windows))]
    0
}

/// Set by xlAutoClose. Later events show that Excel keeps the handlers.
static CLOSED: AtomicBool = AtomicBool::new(false);

fn log(text: &str) {
    static START: OnceLock<Instant> = OnceLock::new();
    let ms = START.get_or_init(Instant::now).elapsed().as_millis();
    let path = std::env::temp_dir().join("xllforge-async-probe.log");
    let file = std::fs::OpenOptions::new()
        .create(true)
        .append(true)
        .open(path);
    if let Ok(mut file) = file {
        let closed = if CLOSED.load(Ordering::SeqCst) {
            " [closed]"
        } else {
            ""
        };
        // One write for each line, because many threads write at the same time.
        let line = format!("{ms:>7} t{:<6}{closed} {text}\n", thread());
        let _ = file.write_all(line.as_bytes());
    }
}

/// The caller must be allowed to call Excel here, or be measuring just that.
fn excel(xlfn: i32, args: &mut [LPXLOPER12]) -> (i32, XLOPER12) {
    let mut result = XLOPER12::NIL;
    // SAFETY: all arguments in this file are live values.
    let status = unsafe { sys::excel12v(xlfn, &mut result, args) };
    (status, result)
}

fn show(xlfn: i32, args: &mut [LPXLOPER12]) -> String {
    let (status, mut result) = excel(xlfn, args);
    let kind = result.base_type();
    // SAFETY: Excel wrote the result, and references read as an error.
    let value = unsafe { XlRef::from_ptr(&result) }.to_value();
    if status == sys::xlretSuccess {
        excel(sys::xlFree, &mut [&mut result]);
    }
    format!("status {status} type {kind:#x} {value:?}")
}

/// Copy of an asynchronous handle.
#[derive(Clone, Copy)]
struct Handle(XLOPER12);
// SAFETY: the handle is opaque and only given back to Excel.
unsafe impl Send for Handle {}

impl Handle {
    /// # Safety
    /// `p` must be the `X` argument of the current call.
    unsafe fn copy(p: LPXLOPER12) -> Self {
        // SAFETY: per the contract.
        Self(unsafe { p.read_unaligned() })
    }

    fn describe(&self) -> String {
        // SAFETY: only read as an integer; Excel always sets this arm.
        let data = unsafe { self.0.val.bigdata };
        // SAFETY: as above.
        let handle = unsafe { data.h.hdata };
        format!(
            "type {:#x} hdata {handle:?} cbData {}",
            self.0.xltype, data.cbData
        )
    }

    fn give(&self, value: XlValue) -> String {
        let result = boundary::value(|| Ok(value));
        // The bit is for return values only.
        // SAFETY: `result` is live and ours until `auto_free`.
        unsafe { (*result).xltype &= !sys::xlbitDLLFree };
        let mut handle = self.0;
        let (status, accepted) = excel(sys::xlAsyncReturn, &mut [&mut handle, result]);
        // SAFETY: as above; Excel does not keep the pointer.
        unsafe {
            (*result).xltype |= sys::xlbitDLLFree;
            addin::auto_free(result);
            let value = XlRef::from_ptr(&accepted).to_value();
            format!(
                "xlAsyncReturn status {status} type {:#x} {value:?}",
                accepted.xltype
            )
        }
    }
}

fn start(label: &str, id: f64, ms: f64, handle: LPXLOPER12) {
    // SAFETY: called with the `X` argument of the current call.
    let handle = unsafe { Handle::copy(handle) };
    let caller = show(sys::xlfCaller, &mut []);
    log(&format!(
        "{label}({id}) entered, {}, caller: {caller}",
        handle.describe()
    ));
    let label = label.to_string();
    std::thread::spawn(move || {
        // Copied whole: the wrapper is what is Send.
        let handle = handle;
        std::thread::sleep(Duration::from_millis(ms as u64));
        let answer = handle.give(XlValue::Num(id));
        log(&format!("{label}({id}) {answer}"));
    });
}

/// Asks for Esc every 50 ms and logs each new answer.
fn poll_abort(label: &str, ms: f64) -> f64 {
    let start = Instant::now();
    let mut last = String::new();
    while start.elapsed().as_millis() < ms as u128 {
        let answer = show(sys::xlAbort, &mut []);
        if answer != last {
            log(&format!("{label} xlAbort {answer}"));
            last = answer;
        }
        std::thread::sleep(Duration::from_millis(50));
    }
    ms
}

fn register_event(procedure: &str, event: i32) -> String {
    let procedure = boundary::value(|| Ok(procedure));
    let number = boundary::value(|| Ok(event));
    let answer = show(sys::xlEventRegister, &mut [procedure, number]);
    // SAFETY: both were made above and are freed once.
    unsafe {
        addin::auto_free(procedure);
        addin::auto_free(number);
    }
    answer
}

export_fn! {
    fn xlAutoOpen() -> i32 {
        CLOSED.store(false, Ordering::SeqCst);
        #[cfg(windows)]
        {
            // Keeps the DLL loaded for good, so that late calls are logged and do not crash.
            const PIN_FROM_ADDRESS: u32 = 1 | 4;
            let mut module = std::ptr::null_mut();
            let address = xlAutoOpen as *const () as *const u16;
            // SAFETY: the address is in this module.
            unsafe { GetModuleHandleExW(PIN_FROM_ADDRESS, address, &mut module) };
        }
        let spec = |procedure: &'static str, name: &'static str, types: &'static str| {
            FunctionSpec::new(procedure, name).type_text(types)
        };
        let ok = addin::auto_open(|| vec![
            spec("a_slow", "A.SLOW", ">BBX"),
            spec("a_safe", "A.SAFE", ">BBX$"),
            spec("a_volatile", "A.VOLATILE", ">BBX$!"),
            spec("a_first", "A.FIRST", ">XB$"),
            spec("a_now", "A.NOW", ">BX$"),
            spec("a_twice", "A.TWICE", ">BX$"),
            spec("a_kind", "A.KIND", ">BX$"),
            spec("a_calls", "A.CALLS", ">BX$"),
            spec("a_never", "A.NEVER", ">BX$"),
            spec("a_busy", "A.BUSY", "BB$"),
            spec("a_events", "A.EVENTS", "QB"),
            spec("a_abort", "A.ABORT", "BB$"),
            spec("a_abort_main", "A.ABORT.MAIN", "BB"),
        ]);
        log("xlAutoOpen");
        log(&format!("ended: {}", register_event("a_ended", sys::xleventCalculationEnded)));
        log(&format!("canceled: {}", register_event("a_canceled", sys::xleventCalculationCanceled)));
        ok
    }

    fn xlAutoClose() -> i32 {
        log("xlAutoClose");
        CLOSED.store(true, Ordering::SeqCst);
        addin::auto_close()
    }

    /// # Safety
    /// Called by Excel with a result of this add-in.
    unsafe fn xlAutoFree12(oper: LPXLOPER12) {
        // SAFETY: all results come from `boundary::value`.
        unsafe { addin::auto_free(oper) }
    }

    fn a_ended() { log("EVENT ended"); }

    fn a_canceled() { log("EVENT canceled"); }

    fn a_slow(id: f64, ms: f64, handle: LPXLOPER12) { start("A.SLOW", id, ms, handle) }

    fn a_safe(id: f64, ms: f64, handle: LPXLOPER12) { start("A.SAFE", id, ms, handle) }

    fn a_volatile(id: f64, ms: f64, handle: LPXLOPER12) { start("A.VOLATILE", id, ms, handle) }

    fn a_first(handle: LPXLOPER12, id: f64) { start("A.FIRST", id, 50.0, handle) }

    /// Delivers before it returns.
    fn a_now(id: f64, handle: LPXLOPER12) {
        // SAFETY: the `X` argument.
        let handle = unsafe { Handle::copy(handle) };
        log(&format!("A.NOW({id}) {}", handle.give(XlValue::Num(id))));
    }

    fn a_twice(id: f64, handle: LPXLOPER12) {
        // SAFETY: the `X` argument.
        let handle = unsafe { Handle::copy(handle) };
        std::thread::spawn(move || {
            let handle = handle;
            std::thread::sleep(Duration::from_millis(50));
            log(&format!("A.TWICE({id}) {}", handle.give(XlValue::Num(id))));
            log(&format!("A.TWICE({id}) {}", handle.give(XlValue::Num(-id))));
        });
    }

    /// Delivers a text, an array, an error, an empty value, or a large array.
    fn a_kind(kind: f64, handle: LPXLOPER12) {
        // SAFETY: the `X` argument.
        let handle = unsafe { Handle::copy(handle) };
        std::thread::spawn(move || {
            use xllforge::{IntoXl, XlError};
            let handle = handle;
            let value = match kind as i32 {
                0 => "text 한글".into_xl(),
                1 => vec![vec![1.0, 2.0], vec![3.0, 4.0]].into_xl(),
                2 => XlValue::Err(XlError::NA),
                3 => XlValue::Nil,
                4 => vec![vec![7.0; 100]; 1000].into_xl(),
                _ => XlValue::Err(XlError::GettingData),
            };
            log(&format!("A.KIND({kind}) {}", handle.give(value)));
        });
    }

    /// Other callbacks on a thread that is not Excel's.
    fn a_calls(id: f64, handle: LPXLOPER12) {
        // SAFETY: the `X` argument.
        let handle = unsafe { Handle::copy(handle) };
        std::thread::spawn(move || {
            let handle = handle;
            std::thread::sleep(Duration::from_millis(50));
            log(&format!("A.CALLS xlGetName {}", show(sys::xlGetName, &mut [])));
            log(&format!("A.CALLS xlfCaller {}", show(sys::xlfCaller, &mut [])));
            log(&format!("A.CALLS({id}) {}", handle.give(XlValue::Num(id))));
        });
    }

    fn a_never(id: f64, handle: LPXLOPER12) {
        // SAFETY: the `X` argument.
        let handle = unsafe { Handle::copy(handle) };
        log(&format!("A.NEVER({id}) {}", handle.describe()));
    }

    /// An ordinary function that blocks its thread.
    fn a_busy(ms: f64) -> f64 {
        std::thread::sleep(Duration::from_millis(ms as u64));
        log(&format!("A.BUSY({ms}) done"));
        ms
    }

    fn a_abort(ms: f64) -> f64 { poll_abort("A.ABORT", ms) }

    fn a_abort_main(ms: f64) -> f64 { poll_abort("A.ABORT.MAIN", ms) }

    /// 1 unregisters the ended event by its registration number, as given by Excel.
    fn a_events(id: f64) -> LPXLOPER12 {
        let number = boundary::value(|| Ok(id));
        let answer = show(sys::xlfUnregister, &mut [number]);
        // SAFETY: made above and freed once.
        unsafe { addin::auto_free(number) };
        log(&format!("xlfUnregister({id}) {answer}"));
        boundary::value(|| Ok(answer))
    }
}
