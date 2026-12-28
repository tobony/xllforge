//! Drives the generated entry points like Excel does. The add-in side is a
//! separate module that contains no unsafe code of its own.

use std::alloc::{GlobalAlloc, Layout, System};
use std::cell::Cell;

use xllforge::{boundary, XlArray, XlError, XlRef, XlValue, LPXLOPER12, XLOPER12};
use xllforge_sys as sys;

#[forbid(unsafe_code)]
mod user_addin {
    xllforge::export_fn! {
        fn it_add(a: f64, b: f64) -> f64 { xllforge::boundary::number(|| a + b) }
    }

    xllforge::addin! {
        name: "test add-in",
        functions: [xllforge::FunctionSpec::new("it_add", "IT.ADD").type_text("BBB$")],
    }
}

/// Counts allocations of the current thread, to find leaks.
struct Counting;

thread_local! {
    static LIVE: Cell<isize> = const { Cell::new(0) };
}

fn count(change: isize) {
    let _ = LIVE.try_with(|live| live.set(live.get() + change));
}

// SAFETY: forwards to the system allocator unchanged.
unsafe impl GlobalAlloc for Counting {
    unsafe fn alloc(&self, layout: Layout) -> *mut u8 {
        count(1);
        // SAFETY: same contract as ours.
        unsafe { System.alloc(layout) }
    }

    unsafe fn dealloc(&self, ptr: *mut u8, layout: Layout) {
        count(-1);
        // SAFETY: same contract as ours.
        unsafe { System.dealloc(ptr, layout) }
    }
}

#[global_allocator]
static ALLOCATOR: Counting = Counting;

fn read(oper: LPXLOPER12) -> XlValue {
    // SAFETY: only called with results that were not freed yet.
    unsafe { XlRef::from_ptr(oper) }.to_value()
}

#[test]
fn auto_free_releases_nested_payloads() {
    let make = || {
        let inner = XlArray::row(vec![XlValue::Str("inner".into())]);
        XlArray::new(
            2,
            2,
            vec![
                XlValue::Str("text".into()),
                XlValue::Multi(inner),
                XlValue::Str(String::new()),
                XlValue::Num(1.0),
            ],
        )
    };
    let before = LIVE.get();
    let result = boundary::value(make);
    // Root, cells and two strings; the nested array was replaced by an error.
    assert_eq!(LIVE.get() - before, 4);
    {
        let XlValue::Multi(array) = read(result) else {
            panic!("expected an array")
        };
        assert_eq!(array.get(0, 0), Some(&XlValue::Str("text".into())));
        assert_eq!(array.get(0, 1), Some(&XlValue::Err(XlError::Value)));
    }
    // SAFETY: freed exactly once.
    unsafe { user_addin::xlAutoFree12(result) };
    assert_eq!(LIVE.get(), before);
}

#[test]
fn auto_free_balances_every_result_kind() {
    let before = LIVE.get();
    let results = [
        boundary::value(|| Ok(1.0)),
        boundary::value(|| Ok("text")),
        boundary::value(|| Ok("")),
        boundary::value(|| Err::<f64, _>(XlError::NA)),
        boundary::value(|| Ok(vec![vec![1.0, 2.0], vec![3.0]])),
        boundary::value(|| Ok(Vec::<f64>::new())),
        std::ptr::null_mut(),
    ];
    for result in results {
        // SAFETY: each result is freed exactly once.
        unsafe { user_addin::xlAutoFree12(result) };
    }
    assert_eq!(LIVE.get(), before);
}

#[test]
fn manager_info_answers_action_one_only() {
    let ask = |num| {
        let mut action = XLOPER12 {
            val: sys::XLOPER12Val { num },
            xltype: sys::xltypeNum,
        };
        // SAFETY: the argument is valid and the result is freed once.
        unsafe {
            let result = user_addin::xlAddInManagerInfo12(&mut action);
            let value = read(result);
            user_addin::xlAutoFree12(result);
            value
        }
    };
    assert_eq!(ask(1.0), XlValue::Str("test add-in".into()));
    assert_eq!(ask(2.0), XlValue::Err(XlError::Value));
}

#[test]
#[cfg(not(windows))]
fn lifecycle_without_excel() {
    assert_eq!(user_addin::it_add(2.0, 3.0), 5.0);
    assert_eq!(
        user_addin::xlAutoOpen(),
        0,
        "there is no host to register with"
    );
    assert_eq!(user_addin::xlAutoClose(), 1);
    assert_eq!(user_addin::xlAutoAdd(), 1);
    assert_eq!(user_addin::xlAutoRemove(), 1);
}
