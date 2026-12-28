use std::collections::HashMap;
use std::sync::mpsc;

use super::*;
use crate::errors::tests::{exclusive, of};
use crate::raw::XlRef;

/// All answers by handle. The tests share it, so each handle is used once.
static ANSWERS: Mutex<Option<HashMap<usize, Vec<XlValue>>>> = Mutex::new(None);

fn record(handle: &mut XLOPER12, value: &mut OwnedOper) -> i32 {
    // SAFETY: `handle` made this one, and `value` is live.
    let (id, value) = unsafe {
        (
            handle.val.bigdata.h.hdata as usize,
            XlRef::from_ptr(value.as_ptr()).to_value(),
        )
    };
    let mut answers = lock(&ANSWERS);
    let answers = answers.get_or_insert_with(HashMap::new);
    answers.entry(id).or_default().push(value);
    sys::xlretSuccess
}

fn answers(id: usize) -> Vec<XlValue> {
    let answers = lock(&ANSWERS);
    let answers = answers.as_ref().and_then(|all| all.get(&id));
    answers.cloned().unwrap_or_default()
}

fn handle() -> (usize, XLOPER12) {
    static NEXT: AtomicUsize = AtomicUsize::new(1);
    let id = NEXT.fetch_add(1, Ordering::Relaxed);
    let data = sys::XLOPER12BigData {
        h: sys::XLOPER12BigDataHandle {
            hdata: id as *mut std::ffi::c_void,
        },
        cbData: 0,
    };
    let val = sys::XLOPER12Val { bigdata: data };
    let xltype = sys::xltypeBigData;
    (id, XLOPER12 { val, xltype })
}

const RECORDING: Calls = Calls {
    deliver: record,
    aborted: || false,
};

fn new_pool(workers: usize, capacity: usize) -> Arc<Pool> {
    Pool::new(RECORDING, workers, capacity, true)
}

fn submit(pool: &Arc<Pool>, work: impl FnOnce(CancelToken) -> XlValue + Send + 'static) -> usize {
    let (id, mut oper) = handle();
    let answer = Answer {
        pool: Arc::clone(pool),
        // SAFETY: `oper` is live and has the type of a handle.
        handle: unsafe { Handle::copy(&mut oper) },
    };
    pool.submit(answer, Box::new(work));
    id
}

const LONG: Duration = Duration::from_secs(30);
const NA: XlValue = XlValue::Err(XlError::NA);

fn wait_for_answer(id: usize) -> XlValue {
    let end = Instant::now() + LONG;
    while answers(id).is_empty() {
        assert!(Instant::now() < end, "no answer for {id}");
        std::thread::sleep(Duration::from_millis(1));
    }
    answers(id).remove(0)
}

#[test]
fn every_call_is_answered_once_although_the_queue_is_small() {
    let pool = new_pool(4, 3);
    let ids: Vec<(usize, usize)> = std::thread::scope(|scope| {
        let submitters: Vec<_> = (0..8_usize)
            .map(|t| {
                let pool = &pool;
                scope.spawn(move || {
                    let one = |i| {
                        let n = t * 1000 + i;
                        (submit(pool, move |_| XlValue::Num(n as f64)), n)
                    };
                    (0..1000).map(one).collect::<Vec<_>>()
                })
            })
            .collect();
        submitters
            .into_iter()
            .flat_map(|s| s.join().unwrap())
            .collect()
    });
    for (id, n) in &ids {
        assert_eq!(wait_for_answer(*id), XlValue::Num(*n as f64));
    }
    assert!(lock(&pool.state).alive <= 4);
    assert!(pool.close(LONG));
    assert!(ids.iter().all(|(id, _)| answers(*id).len() == 1));
    // The threads and the jobs were the other owners.
    assert_eq!(Arc::strong_count(&pool), 1);
}

#[test]
fn a_full_queue_makes_the_caller_wait() {
    let pool = new_pool(1, 1);
    let (release, blocked) = mpsc::channel::<()>();
    let (started, running) = mpsc::channel();
    submit(&pool, move |_| {
        started.send(()).unwrap();
        blocked.recv().unwrap();
        XlValue::Nil
    });
    running.recv().unwrap();
    submit(&pool, |_| XlValue::Nil);
    let (done, returned) = mpsc::channel();
    let third = std::thread::spawn({
        let pool = Arc::clone(&pool);
        move || {
            let id = submit(&pool, |_| XlValue::Num(3.0));
            done.send(()).unwrap();
            id
        }
    });
    assert!(returned.recv_timeout(Duration::from_millis(50)).is_err());
    release.send(()).unwrap();
    returned.recv_timeout(LONG).unwrap();
    assert_eq!(wait_for_answer(third.join().unwrap()), XlValue::Num(3.0));
    assert!(pool.close(LONG));
}

#[test]
fn esc_ends_the_wait_for_a_full_queue() {
    let calls = Calls {
        aborted: || true,
        ..RECORDING
    };
    let pool = Pool::new(calls, 1, 1, true);
    let running = endless(&pool);
    let waiting = submit(&pool, |_| panic!("must not run"));
    let refused = submit(&pool, |_| panic!("must not run"));
    assert_eq!(answers(refused), [NA]);
    assert!(answers(running).is_empty() && answers(waiting).is_empty());
    assert!(pool.close(LONG));
}

/// A call that runs until it is canceled, and says when it has started.
fn endless(pool: &Arc<Pool>) -> usize {
    let (started, running) = mpsc::channel();
    let id = submit(pool, move |cancel| {
        started.send(()).unwrap();
        XlValue::Bool(cancel.wait(LONG))
    });
    running.recv_timeout(LONG).unwrap();
    id
}

#[test]
fn cancellation_reaches_running_and_waiting_calls_but_not_later_ones() {
    let pool = new_pool(1, 100);
    let running = endless(&pool);
    let waiting = submit(&pool, |_| panic!("must not run"));
    pool.cancel();
    assert_eq!(answers(waiting), [NA]);
    assert_eq!(wait_for_answer(running), XlValue::Bool(true));

    // Arrived between the two events, so it belongs to the canceled calculation.
    let late = endless(&pool);
    pool.calculation_ended();
    assert_eq!(wait_for_answer(late), XlValue::Bool(true));

    // The end of an ordinary calculation cancels nothing.
    pool.calculation_ended();
    let next = submit(&pool, |cancel| XlValue::Bool(cancel.is_canceled()));
    assert_eq!(wait_for_answer(next), XlValue::Bool(false));
    assert!(pool.close(LONG));
}

#[test]
fn closing_answers_everything_and_refuses_new_calls() {
    let pool = new_pool(2, 100);
    let mut ids = vec![endless(&pool), endless(&pool)];
    ids.extend((0..10).map(|_| submit(&pool, |_| panic!("must not run"))));
    assert!(pool.close(LONG));
    // All answers were there when `close` returned.
    assert!(ids.iter().all(|id| answers(*id).len() == 1));
    assert_eq!(answers(ids[11]), [NA]);
    submit(&pool, |_| panic!("must not run"));
}

#[test]
fn a_function_that_does_not_stop_is_silenced() {
    let pool = new_pool(1, 100);
    let (release, blocked) = mpsc::channel::<()>();
    let (started, running) = mpsc::channel();
    let id = submit(&pool, move |_| {
        started.send(()).unwrap();
        blocked.recv().unwrap();
        XlValue::Num(1.0)
    });
    running.recv().unwrap();
    let start = Instant::now();
    assert!(!pool.close(Duration::from_millis(50)));
    assert!(start.elapsed() < LONG);
    release.send(()).unwrap();
    drop(pool.wait_until(LONG, |state| state.alive == 0));
    assert_eq!(answers(id), []);
}

#[test]
fn a_dropped_answer_is_an_error() {
    let pool = new_pool(1, 1);
    let id = submit(&pool, |_| panic!("boom"));
    assert_eq!(wait_for_answer(id), XlValue::Err(XlError::Value));
    // The thread survives.
    let id = submit(&pool, |_| XlValue::Num(f64::NAN));
    assert_eq!(wait_for_answer(id), XlValue::Err(XlError::Num));
    assert!(pool.close(LONG));
}

#[test]
fn failures_are_recorded_unless_the_calculation_was_canceled() {
    const PROBE: Function = Function::new("ASYNC.PROBE");
    let _alone = exclusive();
    errors::watch_panics();
    let caller = || Some(crate::host::tests::cells("[b]s", 1, [2, 2, 1, 1]));
    let active = CancelToken::default;
    let fail = |_| Err::<f64, _>(XlFailure::new(XlError::Num, "too hot"));
    let value = PROBE.finish(caller(), active(), fail);
    assert_eq!(value, XlValue::Err(XlError::Num));
    assert_eq!(
        of("ASYNC.PROBE")[0].to_string(),
        "ASYNC.PROBE, [b]s!B3: too hot"
    );
    let boom = |_| -> f64 { panic!("boom") };
    let value = PROBE.finish(caller(), active(), boom);
    assert_eq!(value, XlValue::Err(XlError::Value));
    let message = &of("ASYNC.PROBE")[0].message;
    assert!(message.starts_with("panic: boom ("), "{message}");
    PROBE.finish(caller(), active(), |_| f64::INFINITY);
    assert_eq!(of("ASYNC.PROBE").len(), 3);
    let value = PROBE.finish(caller(), CancelToken::canceled(), fail);
    assert_eq!(value, XlValue::Err(XlError::Num));
    assert_eq!(of("ASYNC.PROBE").len(), 3);
}

#[test]
fn tokens() {
    let token = CancelToken::default();
    assert!(!token.wait(Duration::from_millis(1)));
    let copy = token.clone();
    let waiting = std::thread::spawn(move || {
        let start = Instant::now();
        (copy.wait(LONG), start.elapsed())
    });
    token.cancel();
    let (canceled, time) = waiting.join().unwrap();
    assert!(canceled && time < LONG);
    assert!(token.is_canceled());
}

#[test]
fn only_handles_are_accepted() {
    let mut number = XLOPER12 {
        val: sys::XLOPER12Val { num: 1.0 },
        xltype: sys::xltypeNum,
    };
    // SAFETY: null is allowed, and the others are live.
    unsafe {
        assert!(Handle::copy(std::ptr::null_mut()).is_none());
        assert!(Handle::copy(&mut number).is_none());
        assert!(Handle::copy(&mut handle().1).is_some());
    }
}
