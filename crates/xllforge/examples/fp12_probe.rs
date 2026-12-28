//! Measures how Excel treats `FP12` (`K%`) arguments and results. Not an example to
//! copy: it returns invalid values on purpose. tests/excel-probe/fp12.ps1 runs it and
//! docs/ABI-NOTES.md records the findings.

#![deny(unsafe_op_in_unsafe_fn)]
#![allow(non_snake_case)]

use std::cell::Cell;
use std::sync::atomic::{AtomicUsize, Ordering};
use std::sync::Mutex;
use std::time::Duration;

use xllforge::{addin, boundary, export_fn, FunctionSpec, LPXLOPER12};
use xllforge_sys::FP12;

static CALLS: AtomicUsize = AtomicUsize::new(0);
static FREE12: AtomicUsize = AtomicUsize::new(0);
/// Every block handed to Excel, as (address, number of doubles). Never freed.
static RETURNED: Mutex<Vec<(usize, usize)>> = Mutex::new(Vec::new());

const POISON: f64 = -999.0;

thread_local! {
    static PREVIOUS: Cell<(usize, usize)> = const { Cell::new((0, 0)) };
}

/// Leaks a block whose header may disagree with the number of values.
fn block(rows: i32, columns: i32, values: &[f64]) -> *mut FP12 {
    let header = f64::from_bits((rows as u32 as u64) | ((columns as u32 as u64) << 32));
    let mut data = vec![header];
    data.extend_from_slice(values);
    let block = Box::leak(data.into_boxed_slice()).as_mut_ptr();
    let mut returned = RETURNED.lock().unwrap();
    returned.push((block as usize, values.len()));
    block.cast()
}

fn poison(address: usize, len: usize) {
    for i in 1..=len {
        // SAFETY: `block` leaked 1 + len doubles here. Excel may read them at the
        // same time, which is what the probe is looking for.
        unsafe { (address as *mut f64).add(i).write_volatile(POISON) };
    }
}

/// # Safety
/// `arg` must be an `FP12` argument from Excel.
unsafe fn read(arg: *const FP12) -> (i32, i32, Vec<f64>) {
    // SAFETY: per the contract; the array has rows * columns entries.
    unsafe {
        let (rows, columns) = ((*arg).rows, (*arg).columns);
        let first = arg.cast::<f64>().add(1);
        let values = (0..rows as usize * columns as usize).map(|i| first.add(i).read_unaligned());
        (rows, columns, values.collect())
    }
}

/// # Safety
/// As for [`read`].
unsafe fn describe(arg: *const FP12) -> String {
    CALLS.fetch_add(1, Ordering::SeqCst);
    if arg.is_null() {
        return "null".into();
    }
    // SAFETY: forwarded to the caller.
    let (rows, columns, values) = unsafe { read(arg) };
    let address = arg as usize;
    let returned = RETURNED.lock().unwrap();
    let ours = returned
        .iter()
        .any(|(a, n)| (*a..=a + 8 * n).contains(&address));
    let shown: Vec<String> = values.iter().take(6).map(f64::to_string).collect();
    format!(
        "{rows}x{columns}[{}] align={} memory={}",
        shown.join(","),
        1 << address.trailing_zeros().min(4),
        if ours { "add-in" } else { "excel" }
    )
}

export_fn! {
    fn xlAutoOpen() -> i32 {
        let spec = |procedure: &'static str, name: &'static str, types: &'static str| {
            FunctionSpec::new(procedure, name).type_text(types)
        };
        addin::auto_open(|| vec![
            spec("p_info", "P.INFO", "QK%"),
            spec("p_two", "P.TWO", "QK%K%"),
            spec("p_ret", "P.RET", "K%K%B$"),
            spec("p_late", "P.LATE", "K%B"),
            spec("p_odd", "P.ODD", "K%B"),
            spec("p_stats", "P.STATS", "QB"),
        ])
    }

    fn xlAutoClose() -> i32 { addin::auto_close() }

    /// # Safety
    /// Called by Excel with a result of this add-in.
    unsafe fn xlAutoFree12(oper: LPXLOPER12) {
        FREE12.fetch_add(1, Ordering::SeqCst);
        // SAFETY: only results of `boundary::value` carry xlbitDLLFree.
        unsafe { addin::auto_free(oper) }
    }

    /// # Safety
    /// Called by Excel.
    unsafe fn p_info(a: *const FP12) -> LPXLOPER12 {
        // SAFETY: Excel passes valid arguments.
        boundary::value(|| Ok(unsafe { describe(a) }))
    }

    /// # Safety
    /// Called by Excel.
    unsafe fn p_two(a: *const FP12, b: *const FP12) -> LPXLOPER12 {
        // SAFETY: Excel passes valid arguments.
        boundary::value(|| Ok(unsafe { format!("{} | {}", describe(a), describe(b)) }))
    }

    /// Returns a + delta, after overwriting the previous result of this thread.
    ///
    /// # Safety
    /// Called by Excel.
    unsafe fn p_ret(a: *const FP12, delta: f64) -> *mut FP12 {
        // SAFETY: Excel passes valid arguments.
        let (rows, columns, mut values) = unsafe { read(a) };
        let (address, len) = PREVIOUS.get();
        if address != 0 {
            poison(address, len);
        }
        values.iter_mut().for_each(|v| *v += delta);
        let result = block(rows, columns, &values);
        PREVIOUS.set((result as usize, values.len()));
        result
    }

    /// Returns 1000 x 100 ones, which another thread overwrites after `ms`.
    fn p_late(ms: f64) -> *mut FP12 {
        let result = block(1000, 100, &[1.0; 100_000]);
        let address = result as usize;
        std::thread::spawn(move || {
            std::thread::sleep(Duration::from_micros((ms * 1000.0) as u64));
            poison(address, 100_000);
        });
        result
    }

    fn p_odd(kind: f64) -> *mut FP12 {
        match kind as i32 {
            0 => std::ptr::null_mut(),
            1 => block(1, 6, &[1.0, f64::NAN, f64::INFINITY, f64::NEG_INFINITY, -0.0, 1e-310]),
            2 => block(0, 0, &[7.0]),
            3 => block(0, 3, &[7.0; 3]),
            4 => block(-1, 1, &[7.0]),
            5 => block(1_048_576, 1, &[7.0; 1_048_576]),
            6 => block(1_048_577, 1, &[7.0; 1_048_577]),
            7 => block(1, 16_385, &[7.0; 16_385]),
            _ => block(1, 1, &[f64::NAN]),
        }
    }

    /// The argument only makes the function depend on something.
    fn p_stats(_after: f64) -> LPXLOPER12 {
        let (calls, free12) = (CALLS.load(Ordering::SeqCst), FREE12.load(Ordering::SeqCst));
        let returned = RETURNED.lock().unwrap().len();
        boundary::value(|| Ok(format!("described={calls} fp12_returned={returned} free12={free12}")))
    }
}
