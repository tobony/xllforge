//! The error log: why recent function calls failed.
//!
//! Functions made with `#[xl_fn]` or [`boundary::Function`](crate::boundary::Function)
//! record every failure and every panic here, from all threads. The log keeps the most
//! recent entries only, so its size is bounded. Each add-in has its own.
//!
//! Users read it with the worksheet functions that `diagnostics` in
//! [`addin!`](crate::addin) adds; docs/ERRORS.md describes them. If a debugger or a tool such
//! as DebugView is listening, each entry also goes to `OutputDebugStringW`.

use std::any::Any;
use std::cell::Cell;
use std::collections::VecDeque;
use std::fmt;
use std::sync::atomic::{AtomicUsize, Ordering};
use std::sync::{Mutex, MutexGuard, Once, PoisonError};
use std::time::SystemTime;

use xllforge_sys as sys;

use crate::boundary::guard;
use crate::host::{Cells, Excel};
use crate::{XlError, XlFailure};

/// Entries kept unless `error_log` in `addin!` says otherwise.
pub const DEFAULT_CAPACITY: usize = 1000;
/// Larger values of `error_log` are reduced to this.
pub const MAX_CAPACITY: usize = 100_000;
/// Longer messages are cut, in characters.
pub const MAX_MESSAGE: usize = 500;

/// One failed call.
#[derive(Clone, Debug, PartialEq, Eq)]
#[non_exhaustive]
pub struct ErrorRecord {
    pub time: SystemTime,
    /// Worksheet name of the function.
    pub function: &'static str,
    /// The calling cell, such as `[Book1]Sheet1!B3`. `None` if the function was not
    /// called from a cell.
    pub cell: Option<String>,
    /// What the cell shows.
    pub error: XlError,
    /// Empty if the function returned an error without a message.
    pub message: String,
    place: Option<Place>,
}

#[derive(Clone, Debug, PartialEq, Eq)]
struct Place {
    caller: Cells,
    /// Differs from `caller` for the result of a range calculation.
    spilled: Cells,
}

/// `XF.DIV, [Book1]Sheet1!B3: cannot divide 1 by 0`
impl fmt::Display for ErrorRecord {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        f.write_str(self.function)?;
        if let Some(cell) = &self.cell {
            write!(f, ", {cell}")?;
        }
        match self.message.as_str() {
            "" => write!(f, ": {}", self.error),
            message => write!(f, ": {message}"),
        }
    }
}

static CAPACITY: AtomicUsize = AtomicUsize::new(DEFAULT_CAPACITY);
/// Oldest first.
static LOG: Mutex<VecDeque<ErrorRecord>> = Mutex::new(VecDeque::new());

fn log() -> MutexGuard<'static, VecDeque<ErrorRecord>> {
    LOG.lock().unwrap_or_else(PoisonError::into_inner)
}

/// Used by `addin!`. Zero turns recording off.
#[doc(hidden)]
pub fn set_capacity(capacity: usize) {
    let capacity = capacity.min(MAX_CAPACITY);
    CAPACITY.store(capacity, Ordering::Relaxed);
    let mut log = log();
    let excess = log.len().saturating_sub(capacity);
    log.drain(..excess);
}

pub(crate) fn capacity() -> usize {
    CAPACITY.load(Ordering::Relaxed)
}

/// The latest entries, newest first.
pub fn recent(count: usize) -> Vec<ErrorRecord> {
    log().iter().rev().take(count).cloned().collect()
}

/// Forgets all entries and releases their memory.
pub fn clear() {
    // Dropped after the lock is released.
    let _old = std::mem::take(&mut *log());
}

/// The latest entry from one of these cells. A formula in the cells is preferred to
/// one whose result may only have spilled into them.
pub(crate) fn latest_in(cells: &Cells) -> Option<ErrorRecord> {
    let log = log();
    let find = |select: fn(&Place) -> &Cells| {
        let matches =
            |r: &&ErrorRecord| r.place.as_ref().is_some_and(|p| select(p).overlaps(cells));
        log.iter().rev().find(matches).cloned()
    };
    find(|p| &p.caller).or_else(|| find(|p| &p.spilled))
}

/// Stores a failure of `function`, whose result has `shape`. Must be called while the
/// exported function runs. Never panics.
pub(crate) fn record(function: &'static str, failure: XlFailure, shape: (usize, usize)) {
    if capacity() == 0 {
        return;
    }
    guard(|| store(function, failure, Cells::caller(&Excel), shape));
}

/// The cell for [`record_from`]. `None` also if nothing is recorded anyway.
#[cfg(feature = "async")]
pub(crate) fn caller() -> Option<Cells> {
    if capacity() == 0 {
        return None;
    }
    guard(|| Cells::caller(&Excel)).flatten()
}

/// Like [`record`], but on another thread than the call from Excel.
#[cfg(feature = "async")]
pub(crate) fn record_from(caller: Option<Cells>, function: &'static str, failure: XlFailure) {
    if capacity() > 0 {
        guard(|| store(function, failure, caller, (1, 1)));
    }
}

fn store(
    function: &'static str,
    failure: XlFailure,
    caller: Option<Cells>,
    (rows, cols): (usize, usize),
) {
    let mut record = ErrorRecord {
        time: SystemTime::UNIX_EPOCH,
        function,
        cell: caller.as_ref().map(Cells::to_string),
        error: failure.error(),
        message: shorten(failure.into_message()),
        place: caller.map(|caller| Place {
            spilled: caller.spilled(rows, cols),
            caller,
        }),
    };
    if sys::debug_listening() {
        sys::debug_output(&format!("xllforge: {} {record}", record.error));
    }
    let capacity = capacity();
    let evicted = {
        let mut log = log();
        // Taken here, so that times are in the order of the entries.
        record.time = SystemTime::now();
        let excess = (log.len() + 1).saturating_sub(capacity);
        let evicted = if excess > 0 { log.pop_front() } else { None };
        if capacity > 0 {
            log.push_back(record);
        }
        evicted
    };
    drop(evicted);
}

fn shorten(mut message: String) -> String {
    if let Some((end, _)) = message.char_indices().nth(MAX_MESSAGE) {
        message.truncate(end);
        message.push('…');
        message.shrink_to_fit();
    }
    message
}

thread_local! {
    /// Where the last panic of this thread happened.
    static LOCATION: Cell<Option<String>> = const { Cell::new(None) };
}

/// Remembers where panics happen, which only the panic hook is told. The previous
/// hook still runs. Every add-in has its own copy of the standard library, so this
/// does not affect others.
pub(crate) fn watch_panics() {
    static WATCH: Once = Once::new();
    WATCH.call_once(|| {
        let previous = std::panic::take_hook();
        std::panic::set_hook(Box::new(move |info| {
            let location = info.location().map(ToString::to_string);
            let _ = LOCATION.try_with(|last| last.set(location));
            previous(info);
        }));
    });
}

/// Message for a caught panic: its text and, after [`watch_panics`], its location.
pub(crate) fn panic_message(payload: &(dyn Any + Send)) -> String {
    let text = payload
        .downcast_ref::<&str>()
        .copied()
        .or_else(|| payload.downcast_ref::<String>().map(String::as_str))
        .unwrap_or("no message");
    match LOCATION.try_with(Cell::take).ok().flatten() {
        Some(location) => format!("panic: {text} ({location})"),
        None => format!("panic: {text}"),
    }
}

#[cfg(test)]
pub(crate) mod tests {
    use super::*;
    use crate::host::tests::cells;

    /// The log is shared by all tests of this crate.
    pub fn exclusive() -> MutexGuard<'static, ()> {
        static ALONE: Mutex<()> = Mutex::new(());
        let guard = ALONE.lock().unwrap_or_else(PoisonError::into_inner);
        set_capacity(DEFAULT_CAPACITY);
        clear();
        guard
    }

    /// Entries of one function, newest first; other tests may add their own.
    pub fn of(function: &str) -> Vec<ErrorRecord> {
        let mut records = recent(usize::MAX);
        records.retain(|r| r.function == function);
        records
    }

    fn fail(function: &'static str, message: &str, cell: Option<[i32; 4]>, shape: (usize, usize)) {
        let failure = XlFailure::new(XlError::Num, message);
        store(function, failure, cell.map(|c| cells("[b]s", 1, c)), shape);
    }

    #[test]
    fn oldest_entries_are_dropped() {
        let _alone = exclusive();
        set_capacity(3);
        for i in 0..5 {
            fail("E.RING", &i.to_string(), None, (1, 1));
        }
        assert!(recent(10).len() <= 3);
        assert_eq!(recent(1)[0].message, "4");
        set_capacity(0);
        assert!(recent(10).is_empty());
        fail("E.RING", "x", None, (1, 1));
        assert!(recent(10).is_empty());
        set_capacity(usize::MAX);
        assert_eq!(capacity(), MAX_CAPACITY);
    }

    #[test]
    fn cells_are_found_directly_or_through_their_spill() {
        let _alone = exclusive();
        fail("E.CELL", "own", Some([4, 4, 0, 0]), (1, 1));
        fail("E.CELL", "range", Some([2, 2, 0, 0]), (5, 1));
        let at = |row| latest_in(&cells("[b]s", 1, [row, row, 0, 0])).map(|r| r.message);
        assert_eq!(at(2).as_deref(), Some("range"));
        assert_eq!(at(4).as_deref(), Some("own"));
        assert_eq!(at(5).as_deref(), Some("range"));
        assert_eq!(at(7), None);
        assert_eq!(latest_in(&cells("[b]t", 2, [2, 2, 0, 0])), None);
    }

    #[test]
    fn text_forms() {
        let _alone = exclusive();
        fail("E.TEXT", "too hot", Some([2, 2, 1, 1]), (1, 1));
        assert_eq!(of("E.TEXT")[0].to_string(), "E.TEXT, [b]s!B3: too hot");
        fail("E.TEXT", "", None, (1, 1));
        assert_eq!(of("E.TEXT")[0].to_string(), "E.TEXT: #NUM!");
        fail("E.TEXT", &"가".repeat(MAX_MESSAGE + 1), None, (1, 1));
        let message = &of("E.TEXT")[0].message;
        assert_eq!(message.chars().count(), MAX_MESSAGE + 1);
        assert!(message.ends_with("가…"));
        assert_eq!(
            shorten("가".repeat(MAX_MESSAGE)).chars().count(),
            MAX_MESSAGE
        );
    }

    #[test]
    fn many_threads() {
        let _alone = exclusive();
        set_capacity(100);
        std::thread::scope(|scope| {
            for _ in 0..8 {
                scope.spawn(|| (0..500).for_each(|i| fail("E.MT", &i.to_string(), None, (1, 1))));
            }
        });
        let records = recent(usize::MAX);
        assert_eq!(records.len(), 100);
        assert!(records.windows(2).all(|w| w[0].time >= w[1].time));
    }
}
