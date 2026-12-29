# Error details

A cell can only show `#NUM!` or `#VALUE!`. This guide shows how a function says why, and
how users read it.

## In your functions

Return `XlFailure` instead of `XlError`:

```rust
use xllforge::{xl_fn, XlError, XlFailure};

#[xl_fn(name = "MY.HEAD", thread_safe)]
fn head(pressure: f64) -> Result<f64, XlFailure> {
    if !(0.0..=100.0).contains(&pressure) {
        let message = format!("pressure {pressure} MPa is outside 0..100");
        return Err(XlFailure::new(XlError::Num, message));
    }
    Ok(pressure * 102.15)
}

xllforge::addin! {
    name: "My add-in",
    functions: [head],
    diagnostics: "MY",      // adds MY.LASTERROR and MY.ERRORS
}
```

The cell still shows `#NUM!`. Functions that return `Result<T, XlError>` keep working;
their entries have no message.

| You have | Write |
|---|---|
| `XlError` | `?`, no message |
| `String` or `&str` | `?` or `.into()`, shows `#VALUE!` |
| Any error that can be printed | `.or_xl(XlError::Num)?` with `use xllforge::OrXl` |
| Your own error type | `impl From<MyError> for XlFailure`; then `?` works, and a function can return `Result<T, MyError>` |

All of this also works with `#[xl_fn(broadcast)]`.

## In the worksheet

| Formula | Result |
|---|---|
| `=MY.LASTERROR(B3)` | Why `B3` shows an error. Empty if it shows none |
| `=MY.LASTERROR(B3:B99)` | The latest error in the range. Use `B3#` for a spilled range |
| `=MY.LASTERROR()` | The latest error of the add-in, wherever it happened |
| `=MY.ERRORS()`, `=MY.ERRORS(50)` | The latest 20 or 50 errors, newest first: time, function, cell, error, message |

A message looks like `MY.HEAD, [Book1]Sheet1!B3: pressure 150 MPa is outside 0..100`.

- **With a cell, the answer is always current**, because Excel calculates the cell
  first. Without one, Excel does not know the order and may show the error before the last.
  F9 brings it up to date.
- **An empty answer for a cell with an error** means that the add-in did not cause it, or
  that the entry has been pushed out of the log.
- `=IFERROR(MY.HEAD(A1),0)` shows no error, so `LASTERROR` of that cell is empty.
  `ERRORS` lists it.
- `ERRORS` always fills the number of rows asked for, with blanks at the end, so that a
  new error never makes it run into other cells. The error is text, such as `#NUM!`, so
  that it does not spread to other formulas.
- Both functions are volatile: they run at every recalculation, and Excel asks to save
  the workbook when it is closed. Remove them from finished workbooks.

## What is recorded

- Every `Err` a function returns, and every error value it returns by other means.
- Arguments that cannot be converted: `argument b: cannot use the text "abc"`.
- Panics, with message and source location: `panic: index out of bounds: ... (src/lib.rs:12:5)`.
- Results that Excel cannot show: NaN, infinity, and arrays without cells or larger than a
  worksheet. Single NaN cells in a returned array are not recorded.
- One entry for each `broadcast` call, with the first failure and the number of others:
  `row 1, column 2: cannot divide 2 by 0 (1 other cell failed)`.

**An error value in an argument is passed on without an entry.** One bad cell can make
thousands of others show `#NUM!`; the log keeps the cause, not the consequences. Nor is there an
entry if Excel does not call the function, as with text for a parameter on the
[fast path](MACRO.md#types).

The cell is missing if the function was not called from one, for example with
`Application.Run` in VBA. `Evaluate` reports cell A1. A failing cell gets a new entry each time it is
recalculated.

## Size and debugging

Each add-in keeps its last 1000 entries, with messages cut at 500 characters. Set another
number, up to 100,000, or turn recording off:

```rust
xllforge::addin! { name: "My add-in", functions: [head], diagnostics: "MY", error_log: 5000 }
```

`error_log: 0` turns recording off. The log is in memory only and is emptied when the
add-in is unloaded. Messages may contain values from the worksheet.

Entries also go to `OutputDebugStringW` while a debugger or a tool such as DebugView is
listening. This works without `diagnostics`.

A failing call takes about 3 times as long as one that succeeds, see [PERF.md](PERF.md). Memory stays constant:
80 million failures in one run of Excel added nothing.

In tests, read the log with `xllforge::errors::recent(1)`.
