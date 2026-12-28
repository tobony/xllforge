//! Measures what `xlfCaller`, `xlSheetNm` and reference arguments (type `U`) give in
//! each kind of function, and what recording a failure costs. Not an example to copy.
//! tests/excel-probe/caller.ps1 runs it; docs/ABI-NOTES.md records the findings.

#![deny(unsafe_op_in_unsafe_fn)]
#![allow(non_snake_case)]

use std::sync::atomic::{AtomicUsize, Ordering};
use std::time::Instant;

use xllforge::{addin, boundary, export_fn, FunctionSpec, XlRef, LPXLOPER12, XLOPER12};
use xllforge_sys as sys;

/// Calls of P.REF that found an uncalculated cell.
static UNCALCED: AtomicUsize = AtomicUsize::new(0);

static ZERO: AtomicUsize = AtomicUsize::new(0);

/// The caller frees a successful result with [`free`].
fn excel(xlfn: i32, args: &mut [LPXLOPER12]) -> (i32, XLOPER12) {
    let mut result = XLOPER12::NIL;
    // SAFETY: only used inside worksheet functions, with live arguments.
    let status = unsafe { sys::excel12v(xlfn, &mut result, args) };
    (status, result)
}

fn free(oper: &mut XLOPER12) {
    let mut ignored = XLOPER12::NIL;
    // SAFETY: as above; `oper` is a result of Excel.
    unsafe { sys::excel12v(sys::xlFree, &mut ignored, &mut [oper]) };
}

/// # Safety
/// `oper` must hold a valid value.
unsafe fn describe(oper: &XLOPER12) -> String {
    let area =
        |r: sys::XLREF12| format!("r{}:{} c{}:{}", r.rwFirst, r.rwLast, r.colFirst, r.colLast);
    // SAFETY: the type names the valid arm, and Excel's payloads are readable.
    unsafe {
        match oper.base_type() {
            sys::xltypeSRef => format!("SRef({})", area(oper.val.sref.r#ref)),
            sys::xltypeRef => {
                let mref = oper.val.mref;
                let first = std::ptr::addr_of!((*mref.lpmref).reftbl).cast::<sys::XLREF12>();
                let areas: Vec<_> = (0..usize::from((*mref.lpmref).count))
                    .map(|i| area(first.add(i).read_unaligned()))
                    .collect();
                format!("Ref(sheet={:x} {})", mref.idSheet, areas.join(", "))
            }
            _ => format!("{:?}", XlRef::from_ptr(oper).to_value()),
        }
    }
}

/// Status and value of a call.
fn show(xlfn: i32, args: &mut [LPXLOPER12]) -> String {
    let (status, mut result) = excel(xlfn, args);
    if status != sys::xlretSuccess {
        return format!("status {status}");
    }
    // SAFETY: a successful result is valid until it is freed.
    let text = unsafe { describe(&result) };
    free(&mut result);
    text
}

/// `label` keeps the linker from merging the exported functions. Excel would then see
/// one address registered several times, and use the last type text for all of them.
fn who(label: &str) -> LPXLOPER12 {
    boundary::value(|| {
        let (status, mut caller) = excel(sys::xlfCaller, &mut []);
        if status != sys::xlretSuccess {
            return Ok(format!("status {status}"));
        }
        // SAFETY: a successful result is valid until it is freed.
        let text = unsafe { describe(&caller) };
        let name = show(sys::xlSheetNm, &mut [&mut caller]);
        let id = show(sys::xlSheetId, &mut [&mut caller]);
        free(&mut caller);
        Ok(format!("{label}: {text} name={name} id={id}"))
    })
}

/// # Safety
/// `arg` must be an argument from Excel.
unsafe fn reference(label: &str, arg: LPXLOPER12) -> LPXLOPER12 {
    boundary::value(|| {
        // SAFETY: per the contract.
        let text = unsafe { describe(&arg.read_unaligned()) };
        // SAFETY: as above.
        let kind = unsafe { arg.read_unaligned() }.base_type();
        if kind & (sys::xltypeRef | sys::xltypeSRef) == 0 {
            return Ok(format!("{label}: {text}"));
        }
        let id = show(sys::xlSheetId, &mut [arg]);
        let (status, mut cells) = excel(sys::xlCoerce, &mut [arg]);
        let cells = if status == sys::xlretSuccess {
            // SAFETY: a successful result is valid until it is freed.
            let text = unsafe { describe(&cells) };
            free(&mut cells);
            text
        } else {
            UNCALCED.fetch_add(1, Ordering::SeqCst);
            format!("status {status}")
        };
        let uncalced = UNCALCED.load(Ordering::SeqCst);
        Ok(format!(
            "{label}: {text} id={id} coerced={cells} failed so far={uncalced}"
        ))
    })
}

#[cfg(windows)]
#[link(name = "kernel32")]
extern "system" {
    fn IsDebuggerPresent() -> i32;
    fn OpenFileMappingW(access: u32, inherit: i32, name: *const u16) -> *mut std::ffi::c_void;
    fn CloseHandle(handle: *mut std::ffi::c_void) -> i32;
}

/// Whether a debugger or a viewer such as DebugView receives debug output.
fn listener() -> bool {
    #[cfg(windows)]
    {
        const NAME: [u16; 13] = {
            let (text, mut units, mut i) = (*b"DBWIN_BUFFER\0", [0; 13], 0);
            while i < 13 {
                units[i] = text[i] as u16;
                i += 1;
            }
            units
        };
        // SAFETY: the name is NUL-terminated and the handle is closed once.
        unsafe {
            if IsDebuggerPresent() != 0 {
                return true;
            }
            let buffer = OpenFileMappingW(4, 0, NAME.as_ptr());
            if !buffer.is_null() {
                CloseHandle(buffer);
                return true;
            }
        }
    }
    false
}

fn nanoseconds(mut step: impl FnMut()) -> u128 {
    const RUNS: u32 = 2000;
    let start = Instant::now();
    for _ in 0..RUNS {
        step();
    }
    (start.elapsed() / RUNS).as_nanos()
}

export_fn! {
    fn xlAutoOpen() -> i32 {
        let spec = |procedure: &'static str, name: &'static str, types: &'static str| {
            FunctionSpec::new(procedure, name).type_text(types)
        };
        addin::auto_open(|| vec![
            spec("p_who", "P.WHO", "Q"),
            spec("p_who_safe", "P.WHO.SAFE", "Q$"),
            spec("p_who_macro", "P.WHO.MACRO", "Q#"),
            spec("p_who_block", "P.WHO.BLOCK", "QK%$"),
            spec("p_ref", "P.REF", "QU"),
            spec("p_ref_safe", "P.REF.SAFE", "QU$"),
            spec("p_ref_volatile", "P.REF.VOLATILE", "QU!"),
            spec("p_ref_both", "P.REF.VOLATILE.SAFE", "QU$!"),
            spec("p_cost", "P.COST", "Q$"),
            spec("p_zero", "P.ZERO", "Q"),
            spec("p_twice", "P.TWICE.FIRST", "Q"),
            spec("p_twice", "P.TWICE.LAST", "QQ"),
            spec("p_zero_number", "P.ZERO.NUMBER", "B"),
            spec("p_slow", "P.SLOW", "QQ$"),
        ])
    }

    fn xlAutoClose() -> i32 { addin::auto_close() }

    /// # Safety
    /// Called by Excel with a result of this add-in.
    unsafe fn xlAutoFree12(oper: LPXLOPER12) {
        // SAFETY: all results come from `boundary::value`.
        unsafe { addin::auto_free(oper) }
    }

    fn p_who() -> LPXLOPER12 { who("Q") }

    fn p_who_safe() -> LPXLOPER12 { who("Q$") }

    fn p_who_macro() -> LPXLOPER12 { who("Q#") }

    /// Two names and type texts for one procedure.
    fn p_twice() -> LPXLOPER12 { boundary::value(|| Ok("called")) }

    fn p_zero() -> LPXLOPER12 {
        ZERO.fetch_add(1, Ordering::SeqCst);
        boundary::value(|| Ok(42.0))
    }

    fn p_zero_number() -> f64 {
        // Also reports the calls of p_zero.
        1000.0 + ZERO.load(Ordering::SeqCst) as f64
    }

    /// # Safety
    /// Called by Excel.
    unsafe fn p_who_block(_a: *const sys::FP12) -> LPXLOPER12 { who("QK%$") }

    /// # Safety
    /// Called by Excel.
    unsafe fn p_ref(arg: LPXLOPER12) -> LPXLOPER12 {
        // SAFETY: Excel passes a valid argument.
        unsafe { reference("QU", arg) }
    }

    /// # Safety
    /// Called by Excel.
    unsafe fn p_ref_safe(arg: LPXLOPER12) -> LPXLOPER12 {
        // SAFETY: Excel passes a valid argument.
        unsafe { reference("QU$", arg) }
    }

    /// # Safety
    /// Called by Excel.
    unsafe fn p_ref_volatile(arg: LPXLOPER12) -> LPXLOPER12 {
        // SAFETY: Excel passes a valid argument.
        unsafe { reference("QU!", arg) }
    }

    /// # Safety
    /// Called by Excel.
    unsafe fn p_ref_both(arg: LPXLOPER12) -> LPXLOPER12 {
        // SAFETY: Excel passes a valid argument.
        unsafe { reference("QU$!", arg) }
    }


    /// Returns its argument after 20 ms, or #N/A for a negative number.
    ///
    /// # Safety
    /// Called by Excel.
    unsafe fn p_slow(arg: LPXLOPER12) -> LPXLOPER12 {
        std::thread::sleep(std::time::Duration::from_millis(20));
        boundary::value(|| {
            // SAFETY: Excel passes a valid argument.
            let n: f64 = unsafe { boundary::arg(arg) }?;
            if n < 0.0 { Err(xllforge::XlError::NA) } else { Ok(n) }
        })
    }

    fn p_cost() -> LPXLOPER12 {
        boundary::value(|| {
            let caller = nanoseconds(|| {
                let (_, mut caller) = excel(sys::xlfCaller, &mut []);
                free(&mut caller);
            });
            let name = nanoseconds(|| {
                let (_, mut caller) = excel(sys::xlfCaller, &mut []);
                let (_, mut name) = excel(sys::xlSheetNm, &mut [&mut caller]);
                free(&mut name);
                free(&mut caller);
            });
            let debug = nanoseconds(|| {
                sys::debug_output("xllforge: XF.SAFEDIV, [Book1]Sheet1!A1: cannot divide 1 by 0");
            });
            let listener = nanoseconds(|| {
                std::hint::black_box(listener());
            });
            let clock = nanoseconds(|| {
                std::hint::black_box(std::time::SystemTime::now());
            });
            Ok(format!("ns: caller={caller} caller+name={name} debug_output={debug} listener check={listener} clock={clock}"))
        })
    }
}
