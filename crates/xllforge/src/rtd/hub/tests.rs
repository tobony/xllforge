use std::sync::atomic::{AtomicUsize, Ordering};
use std::sync::{Mutex, MutexGuard};
use std::time::{Duration, Instant};

use super::*;

const LONG: Duration = Duration::from_secs(20);

/// Hands its publishers to the test.
static LAST: Mutex<Vec<Publisher>> = Mutex::new(Vec::new());
static DROPPED: AtomicUsize = AtomicUsize::new(0);
static POSTED: AtomicUsize = AtomicUsize::new(0);
/// The statics above belong to one test at a time.
static ONE_TEST: Mutex<()> = Mutex::new(());

struct Guard;

impl Drop for Guard {
    fn drop(&mut self) {
        DROPPED.fetch_add(1, Ordering::SeqCst);
    }
}

const SOURCES: [RtdSource; 5] = [
    RtdSource::new("test", |_, publisher| {
        lock(&LAST).push(publisher);
        Ok(Subscription::new(Guard))
    }),
    RtdSource::new("now", |topic, publisher| {
        publisher.set(topic.join("+").as_str());
        Ok(Subscription::new(Guard))
    }),
    RtdSource::new("fail", |_, _| Err(XlFailure::new(XlError::Num, "no"))),
    RtdSource::new("panic", |_, _| panic!("oh")),
    RtdSource::new("thread", |topic, publisher| {
        let panics = topic[0] == "panic";
        publisher.spawn(move |publisher| {
            assert!(!panics, "in a thread");
            while !publisher.wait(LONG) {}
        })
    }),
];

fn hub() -> Arc<Hub> {
    Hub::new(SOURCES.to_vec(), || {
        POSTED.fetch_add(1, Ordering::SeqCst);
        true
    })
}

fn start_test() -> MutexGuard<'static, ()> {
    let guard = lock(&ONE_TEST);
    lock(&LAST).clear();
    DROPPED.store(0, Ordering::SeqCst);
    POSTED.store(0, Ordering::SeqCst);
    guard
}

fn strings(texts: &[&str]) -> Vec<String> {
    texts.iter().map(ToString::to_string).collect()
}

fn publisher() -> Publisher {
    lock(&LAST).pop().unwrap()
}

fn failure(error: XlError, message: &str) -> Value {
    Err(XlFailure::new(error, message))
}

#[test]
fn first_values() {
    let _test = start_test();
    let hub = hub();
    let connect = |n, texts: &[&str]| hub.connect(n, strings(texts));
    assert_eq!(
        connect(1, &["now", "a", "b"]),
        Ok(XlValue::Str("a+b".into()))
    );
    assert_eq!(
        connect(2, &["test"]),
        failure(XlError::NA, "waiting for the first value")
    );
    assert_eq!(connect(3, &["fail"]), failure(XlError::Num, "no"));
    let panicked = connect(4, &["panic"]).unwrap_err();
    assert_eq!(panicked.error(), XlError::Value);
    assert!(
        panicked.message().starts_with("panic: oh"),
        "{}",
        panicked.message()
    );
    for unknown in [&["other"][..], &[]] {
        assert!(connect(5, unknown).is_err());
    }
    assert_eq!(hub.explain("fail", &[], XlError::Num).message(), "no");
    assert_eq!(
        hub.explain("test", &[], XlError::NA).message(),
        "waiting for the first value"
    );
    // Values given while connecting are not news.
    assert!(!hub.has_news());
    assert_eq!(POSTED.load(Ordering::SeqCst), 0);
}

#[test]
fn changes_are_coalesced() {
    let _test = start_test();
    let hub = hub();
    let _ = hub.connect(1, strings(&["test", "a"]));
    let a = publisher();
    let _ = hub.connect(2, strings(&["test", "b"]));
    let b = publisher();
    for i in 0..1000 {
        a.set(i);
        b.set(-i);
    }
    assert_eq!(POSTED.load(Ordering::SeqCst), 1);
    assert_eq!(
        hub.refresh(),
        [(1, Ok(XlValue::Int(999))), (2, Ok(XlValue::Int(-999)))]
    );
    assert!(!hub.has_news());
    // The same value again is no change.
    a.set(999);
    assert!(!hub.has_news());
    a.set(1000);
    assert_eq!(POSTED.load(Ordering::SeqCst), 2);
    assert_eq!(hub.refresh(), [(1, Ok(XlValue::Int(1000)))]);
    assert_eq!(hub.refresh(), []);
}

#[test]
fn values_that_do_not_fit() {
    assert_eq!(single_value(2.5), Ok(XlValue::Num(2.5)));
    assert_eq!(single_value(f64::NAN).unwrap_err().error(), XlError::Num);
    assert_eq!(
        single_value(vec![1.0, 2.0]).unwrap_err().error(),
        XlError::Value
    );
    assert_eq!(single_value(XlError::NA), Err(XlError::NA.into()));
}

#[test]
fn disconnecting() {
    let _test = start_test();
    let hub = hub();
    let _ = hub.connect(1, strings(&["test", "a"]));
    let publisher = publisher();
    publisher.set(1);
    assert!(publisher.is_connected());
    assert!(!publisher.wait(Duration::from_millis(1)));
    hub.disconnect(1);
    hub.disconnect(1);
    hub.disconnect(99);
    assert_eq!(DROPPED.load(Ordering::SeqCst), 1);
    assert!(!publisher.is_connected());
    assert!(publisher.wait(LONG));
    // Neither an old change nor a new one reaches Excel.
    publisher.set(2);
    assert_eq!(hub.refresh(), []);
    // A new connection of the same topic is independent of the old one.
    let _ = hub.connect(2, strings(&["test", "a"]));
    publisher.set(3);
    assert_eq!(hub.refresh(), []);
}

#[test]
fn the_same_topic_under_two_numbers() {
    let _test = start_test();
    let hub = hub();
    let _ = hub.connect(1, strings(&["test", "a"]));
    let first = publisher();
    let _ = hub.connect(2, strings(&["test", "a"]));
    let second = publisher();
    first.set(1);
    second.set(2);
    assert_eq!(
        hub.refresh(),
        [(1, Ok(XlValue::Int(1))), (2, Ok(XlValue::Int(2)))]
    );
    hub.disconnect(1);
    second.set(XlError::Div0);
    assert_eq!(hub.refresh(), [(2, Err(XlError::Div0.into()))]);
    let known = hub.explain("test", &["a"], XlError::Div0);
    assert_eq!(known.message(), "");
}

#[test]
fn topics_survive_closing_and_opening() {
    let _test = start_test();
    let old = hub();
    let _ = old.connect(7, strings(&["now", "a"]));
    let _ = old.connect(8, strings(&["test"]));
    let topics = old.topics();
    old.disconnect_all();
    assert_eq!(DROPPED.load(Ordering::SeqCst), 2);

    // Nobody produces values any more, and Excel hears about it.
    let closed = Hub::new(Vec::new(), || true);
    closed.adopt(topics);
    assert!(closed.is_closed() && closed.has_news());
    let values = closed.refresh();
    assert!(values.len() == 2 && values.iter().all(|(_, value)| value.is_err()));
    closed.disconnect(8);

    let new = hub();
    new.adopt(closed.topics());
    assert_eq!(new.refresh(), [(7, Ok(XlValue::Str("a".into())))]);
}

#[test]
fn threads_end_with_their_topics() {
    let _test = start_test();
    let hub = hub();
    let _ = hub.connect(1, strings(&["thread", "x"]));
    let _ = hub.connect(2, strings(&["thread", "y"]));
    assert!(!hub.wait_for_threads(Duration::from_millis(20)));
    let start = Instant::now();
    hub.disconnect_all();
    assert!(hub.wait_for_threads(LONG));
    assert!(start.elapsed() < LONG / 2);
}

#[test]
fn a_panic_in_a_thread_is_shown() {
    let _test = start_test();
    let hub = hub();
    let _ = hub.connect(1, strings(&["thread", "panic"]));
    let end = Instant::now() + LONG;
    let failure = loop {
        let failure = hub.explain("thread", &["panic"], XlError::Value);
        if failure.message().starts_with("panic") || Instant::now() > end {
            break failure;
        }
        std::thread::sleep(Duration::from_millis(1));
    };
    assert!(failure.message().starts_with("panic: in a thread"));
}

#[test]
fn publishing_from_many_threads() {
    let _test = start_test();
    let hub = hub();
    let _ = hub.connect(1, strings(&["test", "many"]));
    let publisher = publisher();
    let mut seen = 0;
    std::thread::scope(|scope| {
        for thread in 0..8 {
            let publisher = publisher.clone();
            scope.spawn(move || (1..=5000).for_each(|i| publisher.set(thread * 10_000 + i)));
        }
        for _ in 0..200 {
            seen += hub.refresh().len();
            std::thread::yield_now();
        }
    });
    let last = hub.explain("test", &["many"], XlError::Value);
    assert_eq!(last.message(), "");
    publisher.set("end");
    assert!(hub.has_news());
    assert_eq!(hub.refresh(), [(1, Ok(XlValue::Str("end".into())))]);
    assert!(seen > 0);
}
