//! Add-in for tests/excel-rtd and tests/excel-probe/rtd.ps1: real-time data that records what
//! Excel does with it, in the file xllforge-rtd-trace.txt of the temporary folder if it exists.

#![forbid(unsafe_code)]

use std::collections::HashMap;
use std::io::Write;
use std::sync::atomic::{AtomicUsize, Ordering};
use std::sync::{Mutex, OnceLock};
use std::time::{Duration, Instant};

use xllforge::rtd::{Publisher, RtdSource, Subscription};
use xllforge::{xl_fn, XlError, XlFailure, XlMatrix, XlValue};

static CONNECTED: AtomicUsize = AtomicUsize::new(0);
static DISCONNECTED: AtomicUsize = AtomicUsize::new(0);
static PUBLISHED: AtomicUsize = AtomicUsize::new(0);
static THREADS: AtomicUsize = AtomicUsize::new(0);

fn log(text: &str) {
    static FILE: OnceLock<Option<Mutex<std::fs::File>>> = OnceLock::new();
    static START: OnceLock<Instant> = OnceLock::new();
    let file = FILE.get_or_init(|| {
        let path = std::env::temp_dir().join("xllforge-rtd-trace.txt");
        let file = std::fs::OpenOptions::new().append(true).open(path);
        file.ok().map(Mutex::new)
    });
    if let Some(file) = file {
        let time = START.get_or_init(Instant::now).elapsed().as_millis();
        let _ = writeln!(file.lock().unwrap(), "{time:>7} {text}");
    }
}

/// Counts the topic as connected until it is dropped.
struct Counted(String);

impl Counted {
    fn new(topic: &[String]) -> Self {
        CONNECTED.fetch_add(1, Ordering::SeqCst);
        log(&format!("source connected {topic:?}"));
        Self(format!("{topic:?}"))
    }
}

impl Drop for Counted {
    fn drop(&mut self) {
        DISCONNECTED.fetch_add(1, Ordering::SeqCst);
        log(&format!("source disconnected {}", self.0));
    }
}

/// Counts running threads.
struct Running;

impl Running {
    fn new() -> Self {
        THREADS.fetch_add(1, Ordering::SeqCst);
        Self
    }
}

impl Drop for Running {
    fn drop(&mut self) {
        THREADS.fetch_sub(1, Ordering::SeqCst);
    }
}

fn number(text: &str) -> Result<u64, XlFailure> {
    text.parse().map_err(|_| "not a whole number".into())
}

/// `tick, id, milliseconds` counts up.
static TICK: RtdSource = RtdSource::new("tick", |topic, publisher| {
    let time = Duration::from_millis(number(&topic[1])?);
    let _ = publisher.clone().spawn(move |publisher| {
        let _running = Running::new();
        for n in 1.. {
            if publisher.wait(time) {
                break;
            }
            publisher.set(f64::from(n));
        }
    })?;
    Ok(Subscription::new(Counted::new(topic)))
});

/// `fast, id` publishes without a pause. The value and its negative are published as a text, so
/// that a torn value would be visible.
static FAST: RtdSource = RtdSource::new("fast", |topic, publisher| {
    let _ = publisher.clone().spawn(|publisher| {
        let _running = Running::new();
        for n in 1_u64.. {
            if !publisher.is_connected() {
                break;
            }
            publisher.set(format!("{n}|{}{n}", "x".repeat((n % 50) as usize)));
            PUBLISHED.fetch_add(1, Ordering::Relaxed);
        }
    })?;
    Ok(Subscription::new(Counted::new(topic)))
});

/// `kind, k` has its value at once.
static KIND: RtdSource = RtdSource::new("kind", |topic, publisher| {
    let kind = topic[0].as_str();
    match kind.split_once(':') {
        Some(("text", length)) => publisher.set("x".repeat(number(length)? as usize)),
        _ => match kind {
            "number" => publisher.set(1.5),
            "true" => publisher.set(true),
            "whole" => publisher.set(7),
            "unicode" => publisher.set("한글 😀"),
            "error" => publisher.set(Err::<f64, _>(XlFailure::new(XlError::Div0, "told so"))),
            "empty" => publisher.set(XlValue::Nil),
            "nan" => publisher.set(f64::NAN),
            "array" => publisher.set(vec![1.0, 2.0]),
            "none" => {}
            "fail" => return Err(XlFailure::new(XlError::Num, "refused to connect")),
            "panic" => panic!("deliberate panic while connecting"),
            "thread-panic" => {
                return publisher.spawn(|_| panic!("deliberate panic in a thread"));
            }
            other => return Err(format!("unknown kind {other}").into()),
        },
    }
    Ok(Subscription::new(Counted::new(topic)))
});

/// `manual, name` shows what `R.PUT` has set.
static MANUAL: RtdSource = RtdSource::new("manual", |topic, publisher| {
    manual().insert(topic[0].clone(), publisher);
    Ok(Subscription::new((
        Counted::new(topic),
        Forget(topic[0].clone()),
    )))
});

fn manual() -> std::sync::MutexGuard<'static, HashMap<String, Publisher>> {
    static PUBLISHERS: OnceLock<Mutex<HashMap<String, Publisher>>> = OnceLock::new();
    PUBLISHERS.get_or_init(Mutex::default).lock().unwrap()
}

struct Forget(String);

impl Drop for Forget {
    fn drop(&mut self) {
        manual().remove(&self.0);
    }
}

/// `stubborn, milliseconds` ignores that it is disconnected.
static STUBBORN: RtdSource = RtdSource::new("stubborn", |topic, publisher| {
    let time = Duration::from_millis(number(&topic[0])?);
    publisher.set("busy");
    publisher.spawn(move |publisher| {
        let _running = Running::new();
        std::thread::sleep(time);
        publisher.set("done");
    })
});

#[xl_fn(name = "R.TICK")]
fn tick(id: String, milliseconds: i32) -> Result<XlValue, XlFailure> {
    log(&format!("R.TICK({id})"));
    TICK.value(&[&id, &milliseconds.to_string()])
}

#[xl_fn(name = "R.FAST")]
fn fast(id: String) -> Result<XlValue, XlFailure> {
    FAST.value(&[&id])
}

#[xl_fn(name = "R.KIND")]
fn kind(kind: String) -> Result<XlValue, XlFailure> {
    log(&format!("R.KIND({kind})"));
    KIND.value(&[&kind])
}

#[xl_fn(name = "R.MANUAL")]
fn manual_value(name: String) -> Result<XlValue, XlFailure> {
    log(&format!("R.MANUAL({name})"));
    MANUAL.value(&[&name])
}

/// `wide, ...` shows the number of its texts and their length.
static WIDE: RtdSource = RtdSource::new("wide", |topic, publisher| {
    let units: usize = topic.iter().map(|s| s.encode_utf16().count()).sum();
    publisher.set(format!("{} {units}", topic.len()));
    Ok(Subscription::default())
});

#[xl_fn(name = "R.WIDE")]
fn wide(texts: i32, length: i32) -> Result<XlValue, XlFailure> {
    let text = "w".repeat(length as usize);
    WIDE.value(&vec![text.as_str(); texts as usize])
}

#[xl_fn(name = "R.STUBBORN")]
fn stubborn(milliseconds: i32) -> Result<XlValue, XlFailure> {
    STUBBORN.value(&[&milliseconds.to_string()])
}

/// Several topics in one formula, as a column.
#[xl_fn(name = "R.SEVERAL")]
fn several(count: i32, milliseconds: i32) -> Result<Vec<Vec<f64>>, XlFailure> {
    let value = |i: i32| match TICK.value(&[&format!("several {i}"), &milliseconds.to_string()]) {
        Ok(XlValue::Num(n)) => Ok(vec![n]),
        Ok(other) => Err(XlFailure::from(format!("unexpected {other:?}"))),
        Err(_) => Ok(vec![-1.0]),
    };
    (0..count).map(value).collect()
}

/// Publishes a value for `R.MANUAL`. Returns whether anybody listens.
#[xl_fn(name = "R.PUT")]
fn put(name: String, value: XlValue) -> bool {
    let publisher = manual().get(&name).cloned();
    publisher.is_some_and(|publisher| {
        publisher.set(value);
        true
    })
}

/// Excel offers no real-time data here, which must give an error and nothing worse.
#[xl_fn(name = "R.THREADSAFE", thread_safe)]
fn thread_safe() -> Result<XlValue, XlFailure> {
    KIND.value(&["number"])
}

/// Topics connected and disconnected so far, running threads, and published values.
#[xl_fn(name = "R.STATS")]
fn stats() -> Result<XlMatrix, XlError> {
    let counts = [&CONNECTED, &DISCONNECTED, &THREADS, &PUBLISHED];
    XlMatrix::from_fn(1, 4, |_, i| counts[i].load(Ordering::SeqCst) as f64)
}

/// Evaluated in xlAutoOpen, before Excel can use the source.
fn traced(source: RtdSource) -> RtdSource {
    xllforge::rtd::set_trace(log);
    log("opening");
    source
}

xllforge::addin! {
    name: "xllforge rtd check",
    functions: [
        tick, fast, kind, manual_value, stubborn, several, put, thread_safe, stats, wide,
    ],
    diagnostics: "R",
    rtd: [traced(TICK), FAST, KIND, MANUAL, STUBBORN, WIDE],
}
