//! Real-time data: cells that change by themselves, through Excel's RTD mechanism.
//!
//! An [`RtdSource`] produces values. It is connected when the first cell asks for a topic, and
//! gives each new value to its [`Publisher`] from any thread. When no cell needs the topic any more,
//! its [`Subscription`] is dropped. The guide with all rules and measurements is docs/RTD.md.
//!
//! ```
//! #![forbid(unsafe_code)]
//! use std::time::Duration;
//! use xllforge::rtd::{Publisher, RtdSource, Subscription};
//! use xllforge::{xl_fn, XlFailure, XlValue};
//!
//! static CLOCK: RtdSource = RtdSource::new("clock", connect);
//!
//! fn connect(topic: &[String], publisher: Publisher) -> Result<Subscription, XlFailure> {
//!     let step: f64 = topic[0].parse().map_err(|_| "the step must be a number")?;
//!     publisher.spawn(move |publisher| {
//!         let mut seconds = 0.0;
//!         // Ends when no cell shows the value any more.
//!         while !publisher.wait(Duration::from_secs(1)) {
//!             seconds += step;
//!             publisher.set(seconds);
//!         }
//!     })
//! }
//!
//! #[xl_fn(name = "MY.CLOCK")]
//! fn clock(step: f64) -> Result<XlValue, XlFailure> {
//!     CLOCK.value(&[&step.to_string()])
//! }
//!
//! xllforge::addin! { name: "My add-in", functions: [clock], rtd: [CLOCK] }
//! # fn main() {}
//! ```

// Elsewhere there is no Excel, so most of it is only used by tests.
#![cfg_attr(not(windows), allow(dead_code, unused_imports))]

mod com;
mod hub;

use std::any::Any;
use std::cell::Cell;
use std::fmt;
use std::sync::{Arc, Mutex, MutexGuard, OnceLock, PoisonError};
use std::thread::ThreadId;
use std::time::Duration;

use xllforge_sys as sys;

use crate::host::{self, Excel};
use crate::raw::OwnedOper;
use crate::{IntoXl, XlError, XlFailure, XlValue};

use hub::{Hub, Topic};

/// How long `xlAutoClose` waits for threads that still produce values.
pub const CLOSE_TIMEOUT: Duration = Duration::from_secs(3);
/// Excel 2021 passes at most 38 texts to a server, although 253 are documented. The first is the
/// name of the source.
pub const MAX_TOPIC_TEXTS: usize = 37;
/// The longest text in a topic that Excel accepts, in UTF-16 units.
pub const MAX_TOPIC_UNITS: usize = 255;

type Connect = fn(&[String], Publisher) -> Result<Subscription, XlFailure>;

/// Produces the values for the topics of one kind. List it under `rtd` in
/// [`addin!`](crate::addin).
#[derive(Clone, Copy)]
pub struct RtdSource {
    name: &'static str,
    connect: Connect,
}

impl RtdSource {
    /// `name` must be unique in the add-in and should never change, because Excel stores it in
    /// workbooks.
    ///
    /// `connect` runs on Excel's main thread when a cell needs a topic that is not connected yet,
    /// so it must return quickly. It gets the texts passed to [`value`](Self::value). If it calls
    /// [`Publisher::set`] itself, the cell shows that value at once, otherwise `#N/A` until the
    /// first value arrives. After an error or a panic the cells show the error until all of
    /// them are gone; Excel does not try again before.
    pub const fn new(name: &'static str, connect: Connect) -> Self {
        Self { name, connect }
    }

    /// The current value of a topic. Excel calculates the cell again whenever it changes.
    ///
    /// Call this in an ordinary `#[xl_fn]` function. Excel does not offer RTD to functions marked
    /// `thread_safe` or `async`; there it fails with a message. The topic must be built from the
    /// arguments alone. If each calculation asked for another topic, each would connect anew.
    ///
    /// An error value is returned as `Err`, with the message given to [`Publisher::set`].
    pub fn value(&self, topic: &[&str]) -> Result<XlValue, XlFailure> {
        let refuse = |message: &str| Err(XlFailure::new(XlError::Value, message));
        if !IN_CALL.with(Cell::get) || !on_main_thread() {
            return refuse(
                "real-time data works only in a plain #[xl_fn] function, without thread_safe, \
                 async or broadcast",
            );
        }
        if topic.len() > MAX_TOPIC_TEXTS {
            return refuse("a real-time data topic has more than 37 texts");
        }
        if topic
            .iter()
            .any(|s| s.encode_utf16().count() > MAX_TOPIC_UNITS)
        {
            return refuse("a text in a real-time data topic is longer than 255 characters");
        }
        let Some(hub) = current() else {
            return refuse("the add-in has no real-time data; list the source under rtd in addin!");
        };
        if !hub.has_source(self.name) {
            return refuse("this source is not listed under rtd in addin!");
        }
        let prog_id = com::prepare()?;
        let text = |s: &str| OwnedOper::text(s, crate::MAX_STR_UNITS);
        let mut args = vec![
            text(&prog_id),
            OwnedOper::new(&XlValue::Missing), // this computer
            text(self.name),
        ];
        args.extend(topic.iter().map(|s| text(s)));
        match host::call(&Excel, sys::xlfRtd, &mut args) {
            Ok(XlValue::Err(error)) => Err(hub.explain(self.name, topic, error)),
            Ok(value) => Ok(value),
            // Excel calls the function again.
            Err(sys::xlretUncalced) => Err(XlError::NA.into()),
            Err(sys::xlretNotThreadSafe) => {
                refuse("Excel offers no real-time data to functions marked thread_safe")
            }
            Err(status) => refuse(&format!("Excel refused real-time data (status {status})")),
        }
    }
}

impl fmt::Debug for RtdSource {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        f.debug_tuple("RtdSource").field(&self.name).finish()
    }
}

/// Gives values for one topic to Excel. Clones belong to the same topic, and every thread can
/// use them.
///
/// Excel fetches values at intervals, every 2 seconds by default, and gets the latest one
/// only. So any number of calls to [`set`](Self::set) uses a constant amount of memory.
#[derive(Clone)]
pub struct Publisher {
    hub: Arc<Hub>,
    topic: Arc<Topic>,
    /// Counts the publishers that may still be in use by threads.
    _user: Arc<()>,
}

impl Publisher {
    /// Replaces the value of the topic. Does nothing once the topic is disconnected, or if the
    /// value is the same as before.
    ///
    /// A topic holds one value: arrays become `#VALUE!`. Errors work as in functions, so
    /// `set(Err::<f64, _>(XlFailure::new(XlError::NA, "server is down")))` shows `#N/A`, and the
    /// message is in the [error log](crate::errors).
    pub fn set(&self, value: impl IntoXl) {
        self.hub.set(&self.topic, hub::single_value(value));
    }

    /// Whether cells still use the topic.
    pub fn is_connected(&self) -> bool {
        self.topic.is_connected()
    }

    /// Waits for `time`, or until the topic is disconnected. Returns whether it is
    /// disconnected, and the thread should end.
    pub fn wait(&self, time: Duration) -> bool {
        self.topic.wait(time)
    }

    /// Runs `work` on a new thread. It should return soon after the topic is disconnected: ask
    /// [`wait`](Self::wait) or [`is_connected`](Self::is_connected) regularly. Disconnecting does
    /// not wait for it, but closing the add-in does, for [`CLOSE_TIMEOUT`].
    ///
    /// If it returns, the last value stays. If it panics, the cells show `#VALUE!`.
    pub fn spawn(
        self,
        work: impl FnOnce(Publisher) + Send + 'static,
    ) -> Result<Subscription, XlFailure> {
        let hub = Arc::clone(&self.hub);
        hub.spawn(self, Box::new(work))?;
        Ok(Subscription::default())
    }
}

impl fmt::Debug for Publisher {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        f.debug_tuple("Publisher")
            .field(&self.topic.strings())
            .finish()
    }
}

/// Keeps a topic going. It is dropped, with whatever it holds, on Excel's main thread when no
/// cell uses the topic any more, or when the add-in is closed.
///
/// If you start threads yourself, instead of with [`Publisher::spawn`], the guard must stop them,
/// and they must have ended when dropping it returns: Excel may unload their code afterwards.
#[derive(Default)]
pub struct Subscription(#[allow(dead_code)] Option<Box<dyn Any + Send>>);

impl Subscription {
    /// Holds any value whose `Drop` ends the production of values.
    pub fn new(guard: impl Any + Send) -> Self {
        Self(Some(Box::new(guard)))
    }
}

impl fmt::Debug for Subscription {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        f.write_str("Subscription")
    }
}

fn lock<T>(mutex: &Mutex<T>) -> MutexGuard<'_, T> {
    mutex.lock().unwrap_or_else(PoisonError::into_inner)
}

thread_local! {
    /// Whether Excel has called a worksheet function on this thread. Only then may the
    /// function call Excel.
    static IN_CALL: Cell<bool> = const { Cell::new(false) };
}

/// Sets `IN_CALL` until it is dropped.
pub(crate) struct CallScope(bool);

impl CallScope {
    pub fn enter() -> Self {
        Self(IN_CALL.with(|c| c.replace(true)))
    }

    /// For calls from Excel that are not worksheet functions, such as those through COM.
    fn leave() -> Self {
        Self(IN_CALL.with(|c| c.replace(false)))
    }
}

impl Drop for CallScope {
    fn drop(&mut self) {
        IN_CALL.with(|c| c.set(self.0));
    }
}

struct Config {
    package: &'static str,
    sources: Vec<RtdSource>,
}

static CONFIG: Mutex<Option<Config>> = Mutex::new(None);
static CURRENT: Mutex<Option<Arc<Hub>>> = Mutex::new(None);
/// The thread that called `xlAutoOpen`.
static MAIN: Mutex<Option<ThreadId>> = Mutex::new(None);

fn current() -> Option<Arc<Hub>> {
    lock(&CURRENT).clone()
}

fn on_main_thread() -> bool {
    *lock(&MAIN) == Some(std::thread::current().id())
}

/// Used by `addin!`, before [`open`].
#[doc(hidden)]
pub fn configure(package: &'static str, sources: Vec<RtdSource>) {
    *lock(&CONFIG) = Some(Config { package, sources });
}

/// Part of `xlAutoOpen`.
pub(crate) fn open() {
    let config = lock(&CONFIG).take();
    let Some(Config { package, sources }) = config else {
        return;
    };
    // Excel may open an add-in twice without closing it.
    let old = current();
    if sources.is_empty() || old.as_ref().is_some_and(|hub| !hub.is_closed()) {
        return;
    }
    *lock(&MAIN) = Some(std::thread::current().id());
    let hub = Hub::new(sources, com::post);
    *lock(&CURRENT) = Some(Arc::clone(&hub));
    com::open(package);
    // Excel does not connect topics again that it has kept while the add-in was closed.
    if let Some(old) = old {
        let topics = old.topics();
        old.disconnect_all();
        hub.adopt(topics);
    }
}

/// Part of `xlAutoClose`: ends all sources and gives everything back to Windows.
pub(crate) fn close() {
    let Some(hub) = current().filter(|hub| !hub.is_closed()) else {
        return;
    };
    let topics = hub.topics();
    // From here on, publishing has no effect.
    hub.disconnect_all();
    let closed = Hub::new(Vec::new(), com::post);
    if com::is_started() {
        // Excel keeps the server until the cells are calculated again. Until then they would show
        // the last values as if nothing had happened, so it is told that they have changed.
        *lock(&CURRENT) = Some(Arc::clone(&closed));
        closed.adopt(topics);
    } else {
        *lock(&CURRENT) = None;
    }
    com::close(hub.wait_for_threads(CLOSE_TIMEOUT));
}

static TRACE: OnceLock<fn(&str)> = OnceLock::new();

/// Reports what Excel does with the server. For the tests of xllforge.
#[doc(hidden)]
pub fn set_trace(trace: fn(&str)) {
    let _ = TRACE.set(trace);
}

fn trace(text: impl FnOnce() -> String) {
    if let Some(trace) = TRACE.get() {
        trace(&text());
    }
}
