//! Add-in for tests/excel-async/run.ps1: asynchronous functions that count what happens to
//! them, with few threads and a short queue.

#![forbid(unsafe_code)]

use std::sync::atomic::{AtomicUsize, Ordering};
use std::sync::OnceLock;
use std::time::{Duration, Instant};

use xllforge::{xl_fn, CancelToken, XlError, XlFailure, XlMatrix};

static STARTED: AtomicUsize = AtomicUsize::new(0);
static FINISHED: AtomicUsize = AtomicUsize::new(0);
static CANCELED: AtomicUsize = AtomicUsize::new(0);

/// Returns `id` after a while, or stops when it is canceled.
#[xl_fn(name = "C.WAIT", async)]
fn wait(id: f64, milliseconds: f64, cancel: CancelToken) -> Result<f64, XlError> {
    STARTED.fetch_add(1, Ordering::SeqCst);
    let canceled = cancel.wait(Duration::from_millis(milliseconds as u64));
    if canceled {
        CANCELED.fetch_add(1, Ordering::SeqCst);
        return Err(XlError::NA);
    }
    FINISHED.fetch_add(1, Ordering::SeqCst);
    Ok(id)
}

/// Does not react to a cancellation.
#[xl_fn(name = "C.STUBBORN", async)]
fn stubborn(id: f64, milliseconds: f64) -> f64 {
    STARTED.fetch_add(1, Ordering::SeqCst);
    std::thread::sleep(Duration::from_millis(milliseconds as u64));
    FINISHED.fetch_add(1, Ordering::SeqCst);
    id
}

/// An ordinary function that blocks Excel, for comparison.
#[xl_fn(name = "C.BLOCK", thread_safe)]
fn block(id: f64, milliseconds: f64) -> f64 {
    std::thread::sleep(Duration::from_millis(milliseconds as u64));
    id
}

#[xl_fn(name = "C.PANIC", async)]
fn panic_demo(text: String) -> Result<f64, XlFailure> {
    panic!("deliberate panic: {text}")
}

/// Row number times 1000 plus column number.
#[xl_fn(name = "C.GRID", async)]
fn grid(rows: i32, columns: i32) -> Result<XlMatrix, XlError> {
    let size = |n: i32| usize::try_from(n).map_err(|_| XlError::Num);
    XlMatrix::from_fn(size(rows)?, size(columns)?, |r, c| {
        ((r + 1) * 1000 + c + 1) as f64
    })
}

#[xl_fn(name = "C.VOLATILE", async, volatile)]
fn volatile() -> f64 {
    STARTED.fetch_add(1, Ordering::SeqCst) as f64
}

/// Milliseconds since the first call. The argument only sets the order of calculation.
#[xl_fn(name = "C.CLOCK", thread_safe)]
fn clock(_after: Option<f64>) -> f64 {
    static START: OnceLock<Instant> = OnceLock::new();
    START.get_or_init(Instant::now).elapsed().as_secs_f64() * 1000.0
}

/// Calls that started, finished and were canceled while they ran.
#[xl_fn(name = "C.COUNTS")]
fn counts() -> String {
    let count = |n: &AtomicUsize| n.load(Ordering::SeqCst);
    format!(
        "{} {} {}",
        count(&STARTED),
        count(&FINISHED),
        count(&CANCELED)
    )
}

xllforge::addin! {
    name: "xllforge async check",
    functions: [wait, stubborn, block, panic_demo, grid, volatile, clock, counts],
    diagnostics: "C",
    async_workers: 8,
    async_queue: 50,
}
