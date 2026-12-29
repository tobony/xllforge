//! Separates the costs of a call for each cell, and shows when Excel copies an `XLOPER12`
//! result. Not an example to copy. tests/excel-probe/scalar.ps1 runs it; docs/PERF.md and
//! docs/ABI-NOTES.md record the findings.

#![deny(unsafe_op_in_unsafe_fn)]
#![allow(non_snake_case)]

use std::cell::{Cell, UnsafeCell};
use std::hint::black_box;
use std::panic::catch_unwind;
use std::sync::atomic::{AtomicBool, AtomicUsize, Ordering};
use std::sync::Mutex;

use xllforge::boundary::{self, Function};
use xllforge::{addin, export_fn, FunctionSpec, XlError, LPXLOPER12};
use xllforge_sys::{self as sys, XLOPER12Val, XLOPER12};

/// A result with a note about where it came from. `oper` comes first, so that a pointer to
/// it is one to the whole.
#[repr(C)]
struct Tagged {
    oper: XLOPER12,
    heap: bool,
    thread: usize,
}

/// All bytes are initialised, because `xlAutoFree12` reads those behind the number.
const fn number(num: f64, bits: u32) -> XLOPER12 {
    let array = sys::XLOPER12Array {
        lparray: std::ptr::null_mut(),
        rows: 0,
        columns: 0,
    };
    let mut val = XLOPER12Val { array };
    val.num = num;
    XLOPER12 {
        val,
        xltype: sys::xltypeNum | bits,
    }
}

const fn tagged(oper: XLOPER12) -> Tagged {
    Tagged {
        oper,
        heap: false,
        thread: 0,
    }
}

static THREADS: AtomicUsize = AtomicUsize::new(0);
/// Counting makes threads wait for each other, so it is off while times are taken.
static COUNTING: AtomicBool = AtomicBool::new(false);
static FREED: AtomicUsize = AtomicUsize::new(0);
static FREED_ELSEWHERE: AtomicUsize = AtomicUsize::new(0);
static SLOTS: Mutex<Vec<usize>> = Mutex::new(Vec::new());

thread_local! {
    static THREAD: Cell<usize> = const { Cell::new(0) };
    static SLOT: UnsafeCell<Tagged> = const { UnsafeCell::new(tagged(XLOPER12::NIL)) };
}

struct Shared(UnsafeCell<Tagged>);
// SAFETY: written never, and Excel only reads it.
unsafe impl Sync for Shared {}
static CONSTANT: Shared = Shared(UnsafeCell::new(tagged(number(1.0, 0))));

/// 1, 2, 3 ... in the order in which threads call for the first time.
fn thread() -> usize {
    THREAD.with(|t| {
        if t.get() == 0 {
            t.set(THREADS.fetch_add(1, Ordering::SeqCst) + 1);
            SLOTS
                .lock()
                .unwrap()
                .push(SLOT.with(UnsafeCell::get) as usize);
        }
        t.get()
    })
}

/// Overwrites the previous result of this thread.
fn slot(num: f64, bits: u32) -> LPXLOPER12 {
    SLOT.with(|slot| {
        let slot = slot.get();
        // SAFETY: only this thread writes here, and nothing holds a reference.
        unsafe {
            (*slot).oper = number(num, bits);
            (*slot).thread = thread();
        }
        slot.cast()
    })
}

fn heap(num: f64) -> LPXLOPER12 {
    let result = Tagged {
        oper: number(num, sys::xlbitDLLFree),
        heap: true,
        thread: thread(),
    };
    Box::into_raw(Box::new(result)).cast()
}

/// # Safety
/// `x` must be an argument from Excel that holds a number.
unsafe fn num(x: LPXLOPER12) -> f64 {
    // SAFETY: per the contract. The probe is only given numbers.
    unsafe { x.read_unaligned().val.num }
}

fn work(x: f64, k: f64) -> f64 {
    x * k + 1.0
}

const FRAMEWORK: Function = Function::new("S.FRAMEWORK");

export_fn! {
    fn xlAutoOpen() -> i32 {
        let spec = |procedure: &'static str, name: &'static str, types: &'static str| {
            FunctionSpec::new(procedure, name).type_text(types)
        };
        // tests/excel-probe/memory.ps1 -Events writes the numbers of events to this file.
        let events = std::env::temp_dir().join("xllforge_scalar_probe_events.txt");
        for event in std::fs::read_to_string(events).unwrap_or_default().split(',') {
            if let Ok(event) = event.trim().parse() {
                register_event(event);
            }
        }
        addin::auto_open(|| vec![
            spec("s_b_bb", "S.B.BB", "BBB$"),
            spec("s_b_bb_main", "S.B.BB.MAIN", "BBB"),
            spec("s_b_bb_guard", "S.B.BB.GUARD", "BBB$"),
            spec("s_b_bb_alloc", "S.B.BB.ALLOC", "BBB$"),
            spec("s_b_qq", "S.B.QQ", "BQQ$"),
            spec("s_q_bb_const", "S.Q.BB.CONST", "QBB$"),
            spec("s_q_bb_slot", "S.Q.BB.SLOT", "QBB$"),
            spec("s_q_bb_callback", "S.Q.BB.CALLBACK", "QBB$"),
            spec("s_q_bb_heap", "S.Q.BB.HEAP", "QBB$"),
            spec("s_q_qq_const", "S.Q.QQ.CONST", "QQQ$"),
            spec("s_q_qq_slot", "S.Q.QQ.SLOT", "QQQ$"),
            spec("s_q_qq_main", "S.Q.QQ.SLOT.MAIN", "QQQ"),
            spec("s_q_qq_heap", "S.Q.QQ.HEAP", "QQQ$"),
            spec("s_q_qq_free_fn", "S.Q.QQ.FREEFN", "QQQ$"),
            spec("s_q_qq_framework", "S.FRAMEWORK", "QQQ$"),
            spec("s_thread_b", "S.THREAD.B", "BB$"),
            spec("s_thread_q", "S.THREAD.Q", "QQ$"),
            spec("s_where", "S.WHERE", "QQQ$"),
            spec("s_count", "S.COUNT", "QB"),
        ])
    }

    fn xlAutoClose() -> i32 { addin::auto_close() }

    /// Handles a calculation event by doing nothing.
    fn s_event() {}

    /// # Safety
    /// Called by Excel with a result of this add-in.
    unsafe fn xlAutoFree12(oper: LPXLOPER12) {
        let tagged = oper.cast::<Tagged>();
        // SAFETY: `s_count`, `boundary` and `s_where` do not use Tagged, but set the
        // reserved bit below; everything else with xlbitDLLFree is a live Tagged.
        unsafe {
            if (*oper).xltype & sys::xltypeNum == 0 || (*oper).val.array.columns == FOREIGN {
                return addin::auto_free(oper);
            }
            if COUNTING.load(Ordering::Relaxed) {
                FREED.fetch_add(1, Ordering::Relaxed);
                if (*tagged).thread != THREAD.get() {
                    FREED_ELSEWHERE.fetch_add(1, Ordering::Relaxed);
                }
            }
            if (*tagged).heap {
                drop(Box::from_raw(tagged));
            }
        }
    }

    fn s_b_bb(x: f64, k: f64) -> f64 { black_box(1); work(x, k) }

    fn s_b_bb_main(x: f64, k: f64) -> f64 { black_box(2); work(x, k) }

    fn s_b_bb_guard(x: f64, k: f64) -> f64 {
        catch_unwind(|| work(black_box(x), k)).unwrap_or(f64::NAN)
    }

    fn s_b_bb_alloc(x: f64, k: f64) -> f64 {
        drop(black_box(Box::new(number(x, 0))));
        work(x, k)
    }

    /// # Safety
    /// Called by Excel with two numbers.
    unsafe fn s_b_qq(x: LPXLOPER12, k: LPXLOPER12) -> f64 {
        // SAFETY: per the contract.
        unsafe { work(num(x), num(k)) }
    }

    fn s_q_bb_const(_x: f64, _k: f64) -> LPXLOPER12 { black_box(3); CONSTANT.0.get().cast() }

    fn s_q_bb_slot(x: f64, k: f64) -> LPXLOPER12 { slot(work(x, k), 0) }

    /// Excel calls xlAutoFree12, which has nothing to do.
    fn s_q_bb_callback(x: f64, k: f64) -> LPXLOPER12 { slot(work(x, k), sys::xlbitDLLFree) }

    fn s_q_bb_heap(x: f64, k: f64) -> LPXLOPER12 { heap(work(x, k)) }

    /// # Safety
    /// Called by Excel.
    unsafe fn s_q_qq_const(_x: LPXLOPER12, _k: LPXLOPER12) -> LPXLOPER12 {
        black_box(4);
        CONSTANT.0.get().cast()
    }

    /// # Safety
    /// Called by Excel with two numbers.
    unsafe fn s_q_qq_slot(x: LPXLOPER12, k: LPXLOPER12) -> LPXLOPER12 {
        black_box(5);
        // SAFETY: per the contract.
        slot(unsafe { work(num(x), num(k)) }, 0)
    }

    /// # Safety
    /// Called by Excel with two numbers.
    unsafe fn s_q_qq_main(x: LPXLOPER12, k: LPXLOPER12) -> LPXLOPER12 {
        black_box(6);
        // SAFETY: per the contract.
        slot(unsafe { work(num(x), num(k)) }, 0)
    }

    /// # Safety
    /// Called by Excel with two numbers.
    unsafe fn s_q_qq_heap(x: LPXLOPER12, k: LPXLOPER12) -> LPXLOPER12 {
        // SAFETY: per the contract.
        heap(unsafe { work(num(x), num(k)) })
    }

    /// Conversion and result of xllforge without the error log.
    ///
    /// # Safety
    /// Called by Excel.
    unsafe fn s_q_qq_free_fn(x: LPXLOPER12, k: LPXLOPER12) -> LPXLOPER12 {
        // SAFETY: Excel passes valid arguments.
        mark(boundary::value(|| unsafe { Ok(work(boundary::arg(x)?, boundary::arg(k)?)) }))
    }

    /// What `#[xl_fn]` generates.
    ///
    /// # Safety
    /// Called by Excel.
    unsafe fn s_q_qq_framework(x: LPXLOPER12, k: LPXLOPER12) -> LPXLOPER12 {
        mark(FRAMEWORK.value(|| {
            // SAFETY: Excel passes valid arguments.
            let (x, k) = unsafe { (FRAMEWORK.arg::<f64>(x, "x")?, FRAMEWORK.arg::<f64>(k, "k")?) };
            Ok(Ok::<f64, XlError>(work(x, k)))
        }))
    }

    fn s_thread_b(_after: f64) -> f64 { thread() as f64 }

    /// # Safety
    /// Called by Excel.
    unsafe fn s_thread_q(_after: LPXLOPER12) -> LPXLOPER12 { slot(thread() as f64, 0) }

    /// Tells whether an argument is a slot of this add-in, and what it holds.
    ///
    /// # Safety
    /// Called by Excel with two numbers.
    unsafe fn s_where(a: LPXLOPER12, b: LPXLOPER12) -> LPXLOPER12 {
        let slots = SLOTS.lock().unwrap().clone();
        let describe = |x: LPXLOPER12| {
            let place = if slots.contains(&(x as usize)) { "slot" } else { "excel" };
            // SAFETY: per the contract.
            format!("{} {place}", unsafe { num(x) })
        };
        boundary::value(|| Ok(format!("{}, {}", describe(a), describe(b))))
    }

    /// 1 starts counting, 0 stops it and reports.
    fn s_count(on: f64) -> LPXLOPER12 {
        let was = COUNTING.swap(on != 0.0, Ordering::SeqCst);
        let (freed, elsewhere) = (FREED.swap(0, Ordering::SeqCst), FREED_ELSEWHERE.swap(0, Ordering::SeqCst));
        boundary::value(|| Ok(format!("counted={was} freed={freed} on another thread={elsewhere}")))
    }
}

fn register_event(event: i32) {
    // The length, then the text.
    let mut name: Vec<u16> = "\u{7}s_event".encode_utf16().collect();
    let str = name.as_mut_ptr();
    let mut procedure = XLOPER12 {
        val: XLOPER12Val { str },
        xltype: sys::xltypeStr,
    };
    let mut event = XLOPER12 {
        val: XLOPER12Val { w: event },
        xltype: sys::xltypeInt,
    };
    let mut result = XLOPER12::NIL;
    let mut args = [&raw mut procedure, &raw mut event];
    // SAFETY: the arguments are live. The result is a number or an error, which need no xlFree.
    unsafe { sys::excel12v(sys::xlEventRegister, &mut result, &mut args) };
}

/// In the unused part of a number: the result was made by xllforge.
const FOREIGN: i32 = 0x5a5a;

fn mark(result: LPXLOPER12) -> LPXLOPER12 {
    // SAFETY: a live result of this thread; a number uses only the first 8 bytes.
    unsafe { (*result).val.array.columns = FOREIGN };
    result
}
