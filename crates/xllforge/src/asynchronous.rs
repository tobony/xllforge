//! Boundary module: asynchronous functions. The function runs on a thread of the add-in, and
//! its result goes to Excel with `xlAsyncReturn`. The rules and measurements behind this
//! are in docs/ASYNC.md.
//!
//! Every handle that Excel gives out is answered exactly once, also after an error, a
//! panic or a cancellation: Excel waits for a missing answer until the user presses a key,
//! and forever if the calculation was started by a program. The only exception is a function
//! that is still running when `xlAutoClose` has waited [`CLOSE_TIMEOUT`] for it.

use std::collections::VecDeque;
use std::sync::atomic::{AtomicBool, AtomicUsize, Ordering};
use std::sync::{Arc, Condvar, Mutex, MutexGuard, PoisonError};
use std::thread::JoinHandle;
use std::time::{Duration, Instant};

use xllforge_sys::{self as sys, LPXLOPER12, XLOPER12};

use crate::boundary::{catch, guard, Function, Reported};
use crate::host::{self, Cells, Excel, Host};
use crate::raw::OwnedOper;
use crate::{errors, IntoXl, XlError, XlFailure, XlValue};

/// Threads unless `async_workers` in `addin!` says otherwise. They mostly wait, so this does
/// not depend on the number of processors.
pub const DEFAULT_WORKERS: usize = 16;
pub const MAX_WORKERS: usize = 256;
/// Waiting calls unless `async_queue` in `addin!` says otherwise.
pub const DEFAULT_QUEUE: usize = 100_000;
/// How long `xlAutoClose` waits for functions that are still running.
pub const CLOSE_TIMEOUT: Duration = Duration::from_secs(3);

static WORKERS: AtomicUsize = AtomicUsize::new(DEFAULT_WORKERS);
static QUEUE: AtomicUsize = AtomicUsize::new(DEFAULT_QUEUE);

/// Used by `addin!`. Applies to the next start of the threads.
pub fn configure(workers: Option<usize>, queue: Option<usize>) {
    if let Some(workers) = workers {
        WORKERS.store(workers.clamp(1, MAX_WORKERS), Ordering::Relaxed);
    }
    if let Some(queue) = queue {
        QUEUE.store(queue.max(1), Ordering::Relaxed);
    }
}

/// Tells an asynchronous function that nobody waits for its result any more: the user
/// has interrupted the calculation, or the add-in is being closed.
///
/// A function with `#[xl_fn(async)]` gets one by declaring a parameter of this type, which
/// Excel does not see. All calls of one calculation share it.
///
/// ```
/// use std::time::Duration;
/// use xllforge::{CancelToken, XlError};
///
/// fn poll_server(cancel: CancelToken) -> Result<f64, XlError> {
///     for _ in 0..3 {
///         // Sleeps, but wakes up at once when the calculation is canceled.
///         if cancel.wait(Duration::from_millis(1)) {
///             return Err(XlError::NA);
///         }
///     }
///     Ok(42.0)
/// }
/// assert_eq!(poll_server(CancelToken::default()), Ok(42.0));
/// assert_eq!(poll_server(CancelToken::canceled()), Err(XlError::NA));
/// ```
///
/// The default is a token that is never canceled.
#[derive(Clone, Debug, Default)]
pub struct CancelToken(Arc<Signal>);

#[derive(Debug, Default)]
struct Signal {
    canceled: AtomicBool,
    lock: Mutex<()>,
    changed: Condvar,
}

impl CancelToken {
    /// A token that is canceled already, for tests.
    pub fn canceled() -> Self {
        let token = Self::default();
        token.cancel();
        token
    }

    pub fn is_canceled(&self) -> bool {
        self.0.canceled.load(Ordering::Acquire)
    }

    /// Waits for `time`, or until the token is canceled. Returns whether it is canceled.
    pub fn wait(&self, time: Duration) -> bool {
        let guard = lock(&self.0.lock);
        let waiting = |_: &mut ()| !self.is_canceled();
        drop(self.0.changed.wait_timeout_while(guard, time, waiting));
        self.is_canceled()
    }

    fn cancel(&self) {
        let _guard = lock(&self.0.lock);
        self.0.canceled.store(true, Ordering::Release);
        self.0.changed.notify_all();
    }
}

fn lock<T>(mutex: &Mutex<T>) -> MutexGuard<'_, T> {
    mutex.lock().unwrap_or_else(PoisonError::into_inner)
}

fn wait<'a, T>(condvar: &Condvar, guard: MutexGuard<'a, T>) -> MutexGuard<'a, T> {
    condvar.wait(guard).unwrap_or_else(PoisonError::into_inner)
}

/// What Excel uses to tell pending calls apart. Copied from the argument, which is only
/// valid during the call.
struct Handle(XLOPER12);

// SAFETY: the handle is a number to us. It is never followed as a pointer and only given
// back to Excel, which allows that on every thread.
unsafe impl Send for Handle {}

impl Handle {
    /// # Safety
    ///
    /// `oper` must be null or the `X` argument that Excel passed to the current call.
    unsafe fn copy(oper: LPXLOPER12) -> Option<Self> {
        if oper.is_null() {
            return None;
        }
        // SAFETY: non-null and readable per the contract. 32-bit callers do not guarantee
        // the alignment.
        let oper = unsafe { oper.read_unaligned() };
        (oper.base_type() == sys::xltypeBigData).then_some(Self(oper))
    }
}

/// What the pool needs from Excel. Replaced in tests.
#[derive(Clone, Copy)]
struct Calls {
    /// Gives a result to Excel and returns the `xlret*` status.
    deliver: fn(&mut XLOPER12, &mut OwnedOper) -> i32,
    /// Whether the user has pressed Esc.
    aborted: fn() -> bool,
}

const EXCEL: Calls = Calls {
    deliver: |handle, value| host::async_return(&Excel, handle, value),
    aborted: || host::aborted(&Excel),
};

/// How often a call that waits for space in the queue asks whether it should give up.
const ABORT_INTERVAL: Duration = Duration::from_millis(50);

/// The duty to answer one call. If it is dropped before, the cell shows `#VALUE!`.
struct Answer {
    pool: Arc<Pool>,
    handle: Option<Handle>,
}

impl Answer {
    fn give(mut self, value: XlValue) {
        self.send(value);
    }

    fn send(&mut self, value: XlValue) {
        let Some(mut handle) = self.handle.take() else {
            return;
        };
        let mut value = OwnedOper::new(&value.into_returnable());
        if !self.pool.start_delivery() {
            return;
        }
        let status = (self.pool.calls.deliver)(&mut handle.0, &mut value);
        self.pool.end_delivery();
        // Excel may refuse results of a canceled calculation.
        if status != sys::xlretSuccess && status != sys::xlretInvAsynchronousContext {
            sys::debug_output(&format!("xllforge: xlAsyncReturn failed: {status}"));
        }
    }
}

impl Drop for Answer {
    fn drop(&mut self) {
        self.send(XlValue::Err(XlError::Value));
    }
}

struct Job {
    answer: Answer,
    token: CancelToken,
    work: Box<dyn FnOnce(CancelToken) -> XlValue + Send>,
}

/// The threads of the add-in and the calls that wait for them.
struct Pool {
    calls: Calls,
    workers: usize,
    capacity: usize,
    state: Mutex<State>,
    /// There is a new job, or the pool is closed.
    work: Condvar,
    /// Something else in the state has changed.
    changed: Condvar,
}

struct State {
    open: bool,
    queue: VecDeque<Job>,
    /// Belongs to all calls since the last cancellation.
    token: CancelToken,
    /// Between the events "canceled" and "ended" of one calculation.
    canceling: bool,
    threads: Vec<JoinHandle<()>>,
    /// Threads that have not finished, and those of them that wait for a job.
    alive: usize,
    idle: usize,
    /// Calls of `deliver` that have not returned.
    delivering: usize,
    /// Nothing may be delivered any more.
    silent: bool,
    /// Keeps the add-in in memory while its threads run.
    module: Option<sys::ModuleReference>,
}

impl Pool {
    fn new(calls: Calls, workers: usize, capacity: usize, open: bool) -> Arc<Self> {
        Arc::new(Self {
            calls,
            workers,
            capacity,
            state: Mutex::new(State {
                open,
                queue: VecDeque::new(),
                token: CancelToken::default(),
                canceling: false,
                threads: Vec::new(),
                alive: 0,
                idle: 0,
                delivering: 0,
                silent: false,
                module: None,
            }),
            work: Condvar::new(),
            changed: Condvar::new(),
        })
    }

    fn start_delivery(&self) -> bool {
        let mut state = lock(&self.state);
        state.delivering += usize::from(!state.silent);
        !state.silent
    }

    fn end_delivery(&self) {
        lock(&self.state).delivering -= 1;
        self.changed.notify_all();
    }

    /// Queues a call. If the queue is full, waits until there is space or the user presses
    /// Esc. Excel cannot raise its event meanwhile, because it waits for this call.
    fn submit(
        self: &Arc<Self>,
        answer: Answer,
        work: Box<dyn FnOnce(CancelToken) -> XlValue + Send>,
    ) {
        let mut state = lock(&self.state);
        while state.open && state.queue.len() >= self.capacity {
            let result = self.changed.wait_timeout(state, ABORT_INTERVAL);
            let (guard, time) = result.unwrap_or_else(PoisonError::into_inner);
            state = guard;
            if time.timed_out() {
                // Not while holding the lock: other threads deliver meanwhile.
                drop(state);
                if (self.calls.aborted)() {
                    return answer.give(XlValue::Err(XlError::NA));
                }
                state = lock(&self.state);
            }
        }
        if !state.open {
            drop(state);
            return answer.give(XlValue::Err(XlError::NA));
        }
        let token = state.token.clone();
        state.queue.push_back(Job {
            answer,
            token,
            work,
        });
        if state.queue.len() > state.idle && state.alive < self.workers {
            self.add_thread(&mut state);
        }
        // Without any thread the job would wait forever.
        let stranded = if state.alive == 0 {
            std::mem::take(&mut state.queue)
        } else {
            VecDeque::new()
        };
        drop(state);
        self.work.notify_one();
        // Answers with #VALUE!.
        drop(stranded);
    }

    fn add_thread(self: &Arc<Self>, state: &mut State) {
        if state.module.is_none() {
            state.module = sys::ModuleReference::new();
        }
        let pool = Arc::clone(self);
        let thread = std::thread::Builder::new()
            .name("xllforge async".into())
            .spawn(move || pool.run());
        match thread {
            Ok(thread) => {
                state.alive += 1;
                state.threads.push(thread);
            }
            Err(e) => sys::debug_output(&format!("xllforge: cannot start a thread: {e}")),
        }
    }

    /// Body of each thread.
    fn run(&self) {
        let mut state = lock(&self.state);
        loop {
            if let Some(Job {
                answer,
                token,
                work,
            }) = state.queue.pop_front()
            {
                drop(state);
                self.changed.notify_all();
                // If `work` panics, dropping the answer sends an error.
                guard(move || answer.give(work(token)));
                state = lock(&self.state);
            } else if state.open {
                state.idle += 1;
                state = wait(&self.work, state);
                state.idle -= 1;
            } else {
                break;
            }
        }
        state.alive -= 1;
        drop(state);
        self.changed.notify_all();
    }

    /// Cancels all calls so far. Those that wait in the queue are answered here.
    fn cancel(&self) {
        let (token, queue) = {
            let mut state = lock(&self.state);
            state.canceling = true;
            (
                std::mem::take(&mut state.token),
                std::mem::take(&mut state.queue),
            )
        };
        token.cancel();
        self.changed.notify_all();
        for job in queue {
            job.answer.give(XlValue::Err(XlError::NA));
        }
    }

    /// After a cancellation, also cancels the calls that arrived since.
    fn calculation_ended(&self) {
        let canceling = std::mem::take(&mut lock(&self.state).canceling);
        if canceling {
            self.cancel();
            lock(&self.state).canceling = false;
        }
    }

    /// Cancels everything and waits for the threads. Afterwards nothing is delivered any
    /// more. Returns whether all threads have ended.
    fn close(&self, timeout: Duration) -> bool {
        lock(&self.state).open = false;
        self.cancel();
        self.work.notify_all();
        let mut state = self.wait_until(timeout, |state| state.alive == 0);
        state.silent = true;
        if state.alive > 0 {
            drop(state);
            // Delivering is quick; the limit only prevents that Excel hangs.
            drop(self.wait_until(timeout, |state| state.delivering == 0));
            return false;
        }
        let threads = std::mem::take(&mut state.threads);
        let module = state.module.take();
        drop(state);
        for thread in threads {
            let _ = thread.join();
        }
        if let Some(module) = module {
            // SAFETY: Excel has its own reference while it calls xlAutoClose, and the
            // threads that this one protected have ended.
            unsafe { module.release() };
        }
        true
    }

    fn wait_until(
        &self,
        timeout: Duration,
        done: impl Fn(&State) -> bool,
    ) -> MutexGuard<'_, State> {
        let end = Instant::now() + timeout;
        let mut state = lock(&self.state);
        while !done(&state) {
            let left = end.saturating_duration_since(Instant::now());
            if left.is_zero() {
                break;
            }
            let result = self.changed.wait_timeout(state, left);
            state = result.unwrap_or_else(PoisonError::into_inner).0;
        }
        state
    }
}

/// The pool between `xlAutoOpen` and `xlAutoClose`. Its threads start with the first call.
struct Current {
    open: bool,
    pool: Option<Arc<Pool>>,
}

static CURRENT: Mutex<Current> = Mutex::new(Current {
    open: false,
    pool: None,
});

fn pool() -> Arc<Pool> {
    let mut current = lock(&CURRENT);
    let open = current.open;
    let new = || {
        let (workers, queue) = (&WORKERS, &QUEUE);
        Pool::new(
            EXCEL,
            workers.load(Ordering::Relaxed),
            queue.load(Ordering::Relaxed),
            open,
        )
    };
    match open {
        true => Arc::clone(current.pool.get_or_insert_with(new)),
        false => new(),
    }
}

/// Part of `xlAutoOpen`: accepts calls, and asks Excel for the calculation events.
pub(crate) fn open(host: &dyn Host) {
    lock(&CURRENT).open = true;
    for (procedure, event) in [
        (
            "xllforge_calculation_canceled",
            sys::xleventCalculationCanceled,
        ),
        ("xllforge_calculation_ended", sys::xleventCalculationEnded),
    ] {
        let mut args = [
            OwnedOper::text(procedure, crate::MAX_STR_UNITS),
            OwnedOper::new(&XlValue::Int(event)),
        ];
        // The number in the result can be negative, unlike the documentation says.
        match host::call(host, sys::xlEventRegister, &mut args) {
            Ok(XlValue::Int(id)) if id != 0 => {}
            other => {
                sys::debug_output(&format!("xllforge: cannot register {procedure}: {other:?}"))
            }
        }
    }
}

/// Part of `xlAutoClose`. Excel itself forgets the events when it unloads the add-in.
pub(crate) fn close() {
    let pool = {
        let mut current = lock(&CURRENT);
        current.open = false;
        current.pool.take()
    };
    if pool.is_some_and(|pool| !pool.close(CLOSE_TIMEOUT)) {
        sys::debug_output(
            "xllforge: an asynchronous function is still running; the add-in stays in memory",
        );
    }
}

/// Body of the exported handler for `xleventCalculationCanceled`.
pub fn calculation_canceled() {
    guard(|| {
        let pool = lock(&CURRENT).pool.clone();
        if let Some(pool) = pool {
            pool.cancel();
        }
    });
}

/// Body of the exported handler for `xleventCalculationEnded`.
pub fn calculation_ended() {
    guard(|| {
        let pool = lock(&CURRENT).pool.clone();
        if let Some(pool) = pool {
            pool.calculation_ended();
        }
    });
}

impl Function {
    /// Starts a function registered as asynchronous, such as `>QX`. `convert` runs now and
    /// reads the arguments. The function it returns runs later on a thread of the add-in,
    /// and Excel then gets its result.
    ///
    /// If the queue is full, this waits until there is space.
    ///
    /// # Safety
    ///
    /// `handle` must be null or the `X` argument that Excel passed to the current call.
    pub unsafe fn start<R: IntoXl, W: FnOnce(CancelToken) -> R + Send + 'static>(
        self,
        handle: LPXLOPER12,
        convert: impl FnOnce() -> Result<W, Reported>,
    ) {
        // SAFETY: forwarded to the caller.
        let Some(handle) = (unsafe { Handle::copy(handle) }) else {
            return sys::debug_output("xllforge: an asynchronous call without a handle");
        };
        guard(|| {
            let pool = pool();
            let answer = Answer {
                pool: Arc::clone(&pool),
                handle: Some(handle),
            };
            match self.run(XlError::Value, convert) {
                Ok(work) => {
                    // Excel does not say it later, on another thread.
                    let caller = errors::caller();
                    pool.submit(
                        answer,
                        Box::new(move |token| self.finish(caller, token, work)),
                    );
                }
                Err(error) => answer.give(XlValue::Err(error)),
            }
        });
    }

    /// Runs the function on the current thread and records why it fails.
    fn finish<R: IntoXl>(
        self,
        caller: Option<Cells>,
        token: CancelToken,
        work: impl FnOnce(CancelToken) -> R,
    ) -> XlValue {
        let report = |failure: XlFailure| {
            let error = failure.error();
            // After a cancellation nobody sees the result, and errors are expected.
            if !token.is_canceled() {
                errors::record_from(caller, self.name, failure);
            }
            XlValue::Err(error)
        };
        let mine = token.clone();
        match catch(|| work(mine).into_result(), errors::panic_message) {
            Ok(Ok(value)) => {
                if let Some(failure) = value.unreturnable() {
                    report(failure);
                }
                value
            }
            Ok(Err(failure)) => report(failure),
            Err(message) => report(XlFailure::new(XlError::Value, message)),
        }
    }
}

#[cfg(test)]
mod tests;
