# Asynchronous functions

An ordinary worksheet function blocks one calculation thread until it returns. An asynchronous
one gives the thread back at once, and its result follows later. Use it for functions that
**wait**: for a server, a database, a file, another process.

- [In your functions](#in-your-functions)
- [What users see](#what-users-see)
- [The contract with Excel](#the-contract-with-excel): sources and measurements

## In your functions

Turn on the feature in `Cargo.toml` and mark an ordinary function that may block:

```toml
xllforge = { git = "https://github.com/tobony/xllforge", features = ["async"] }
```

```rust
use std::time::Duration;
use xllforge::{xl_fn, CancelToken, XlError, XlFailure};

#[xl_fn(name = "MY.PRICE", async)]
fn price(item: String, cancel: CancelToken) -> Result<f64, XlFailure> {
    let request = server::ask(&item)?;                 // your code
    while !request.is_ready() {
        if cancel.wait(Duration::from_millis(50)) {    // sleeps, wakes up when canceled
            return Err(XlError::NA.into());
        }
    }
    Ok(request.price())
}
```

This is not Rust's `async fn`, and no runtime such as Tokio is involved: the function runs on
a thread of the add-in. xllforge uses only the standard library.

- **Parameters and results** are the same types as in other functions. All arguments are
  `Q`, see [MACRO.md](MACRO.md#types), and are copied before the function starts. Omitted
  arguments, error values and messages work as usual.
- **Several calls run at the same time**, so the function must cope with that, like a
  `thread_safe` one. That option may be given, but changes nothing.
- **`CancelToken`** is optional and can be any parameter. Excel does not see it. It is set
  when the user interrupts the calculation and when the add-in is closed. Ask
  `is_canceled()` between steps, or use `wait` instead of `sleep`. What the function returns
  afterwards is ignored and not recorded. In tests, use `CancelToken::default()` and
  `CancelToken::canceled()`.
- **A panic** shows `#VALUE!`. The message is in the [error log](ERRORS.md), like every other
  failure, with the cell of the formula.
- `broadcast` cannot be combined with `async`.
- **Do not make fast functions asynchronous.** Handing over a call costs far more than adding
  two numbers.

### Threads and queue

```rust
xllforge::addin! {
    name: "My add-in",
    functions: [price],
    async_workers: 32,      // 16 by default, at most 256
    async_queue: 10_000,    // 100,000 by default
}
```

`async_workers` calls run at a time. The threads start when they are needed and stay until the
add-in is closed. For functions that calculate instead of waiting, more threads than
processors do not help.

The other calls wait in the queue. **If the queue is full, Excel's calculation threads wait
for space**, as they would for an ordinary function. No call is refused, so load never puts an
error in a cell. Esc still works, within about a second.

## What users see

Measured in 64-bit Excel 2021 with `tests/excel-async/run.ps1` and `tests/excel-probe/async.ps1`.

- **The calculation goes on** with all cells that do not depend on a pending result, and ends
  when the last result has arrived. 1000 calls of 100 ms took 7 s with 16 threads.
- **Until then the calculation is not finished.** The status bar shows `Calculating` or
  `Calculate`, and cells keep their previous value.
- **Any key interrupts it at once**, also Esc: 1000 pending calls stopped within 0.15 s, while
  blocking functions of 1 s took 1.5 s. Interrupted cells show `#CALC!` until they are calculated
  again. With automatic calculation Excel does that by itself, and calls the functions again.
- **Programs have to wait.** A call through COM, for example from PowerShell, returns only when
  all results are there. So do `Application.Run` and `Evaluate`. No extra call such as
  `CalculateUntilAsyncQueriesDone` was needed.

This is how Excel implements asynchronous functions. It frees the calculation threads; it does not
let users work on for minutes while a result is on its way. [Real-time data](RTD.md) does.

### Closing

`xlAutoClose` stops accepting calls, cancels all others and waits for the threads, for 3 seconds
at most. The DLL is then unloaded as usual.

A function that is still running after that cannot be stopped. xllforge discards its result
and **keeps the DLL in memory until Excel exits**, because the thread needs its code. The
file stays locked for that time. The add-in can be loaded again meanwhile. To avoid this, react to
the `CancelToken` and give network calls a timeout.

## The contract with Excel

Sources: Microsoft's XLL SDK documentation
([asynchronous functions][sdk-async], [`xlAsyncReturn`][sdk-return],
[`xlEventRegister`][sdk-register], [events][sdk-events], [`xlfRegister`][sdk-type],
[`xlAbort`][sdk-abort], [`xlAutoClose`][sdk-close]),
the implementations in [xlfn] and [Excel-DNA][dna], and measurements in 64-bit Excel 2021
(16.0.20326) on 2026-12-29. **32-bit Excel was not measured**; x86 is tested with the mock host.

[sdk-async]: https://learn.microsoft.com/en-us/office/client-developer/excel/asynchronous-user-defined-functions
[sdk-return]: https://learn.microsoft.com/en-us/office/client-developer/excel/xlasyncreturn
[sdk-register]: https://learn.microsoft.com/en-us/office/client-developer/excel/xleventregister
[sdk-events]: https://learn.microsoft.com/en-us/office/client-developer/excel/handling-events
[sdk-type]: https://learn.microsoft.com/en-us/office/client-developer/excel/xlfregister-form-1
[sdk-abort]: https://learn.microsoft.com/en-us/office/client-developer/excel/xlabort
[sdk-close]: https://learn.microsoft.com/en-us/office/client-developer/excel/xlautoclose
[xlfn]: https://github.com/nakashima-hikaru/xlfn/blob/main/guide/src/async-functions.md
[dna]: https://github.com/Excel-DNA/ExcelDna/blob/master/Source/ExcelDna.Integration/ExcelAsyncHandle.cs

### Registration

| Rule | Source |
|---|---|
| The type text starts with `>` (no result) and has one `X`, the handle, anywhere among the arguments: `>QQX$`. xllforge puts it last | [SDK][sdk-async]; `>XB$` works too |
| `X` is not an argument for users: it has no name and no description | Measured |
| `$` lets Excel run the part that starts the call on all calculation threads. xllforge always sets it, because it only copies the arguments and queues the call | [SDK][sdk-async]; without `$`, all calls start on the main thread |
| A function cannot be both asynchronous and cluster-safe (`&`) | [SDK][sdk-async] |
| `!` (volatile) works; a result does not start the next calculation | Measured |
| Excel 2010 is the first version with `X` and the events | [SDK][sdk-register]; not tested. Older versions should refuse the registration, and only that function is missing |

### Handle

- The argument points to an `XLOPER12` of type `xltypeBigData`. It is only valid during the call,
  like all arguments, so the 32 bytes are copied.
- `hdata` holds a small number that grows by one with each call, and `cbData` is 0 (measured). So
  there is nothing behind it to copy, and it must not be followed as a pointer.

### `xlAsyncReturn`

| Question | Answer |
|---|---|
| Which thread | Any, at any time, also before the function that got the handle returns |
| Other callbacks on such a thread | Not allowed ([SDK][sdk-async]). `xlGetName` and `xlfCaller` fail with status 32. So xllforge asks for the calling cell before it queues the call |
| Who owns the value | The add-in. It frees the value after the call, without `xlbitDLLFree` ([SDK][sdk-return]). Texts, errors, empty values and arrays of 100,000 cells arrive |
| Its result | Status 0. **The documented `TRUE` is not there**: the type of the result is 0. xllforge ignores it |
| Second answer for a handle | Accepted and ignored |
| Answer after a cancellation, or after the workbook was closed | Accepted and ignored. The SDK also defines `xlretInvAsynchronousContext` (256), which was never seen |
| **No answer** | **Excel waits.** The user can press a key, but a program that started the calculation waits forever |

Therefore xllforge answers every handle exactly once: after errors, panics and cancellations, and
if no thread can be started. The only exception is a function that outlives `xlAutoClose`.

### Calculation events

- `xlEventRegister` takes the name of an exported procedure without arguments, and the event: 1 for
  ended, 2 for canceled. xllforge exports `xllforge_calculation_ended` and
  `xllforge_calculation_canceled` with the feature `async`, and registers them if the add-in
  has an asynchronous function.
- The result is an integer that is often **negative**; the SDK says it is above 0 on success.
- Both arrive on the main thread. "Canceled" comes when any key interrupts the calculation, and
  "ended" some milliseconds later.
- "Ended" also came after calculations started through COM, although the [SDK][sdk-events] says that
  programmatic recalculation raises no events. xllforge does not depend on it: the event is
  only used after a cancellation, for calls that arrived between the two.
- There is no documented way to unregister an event. Excel lists the handlers in
  `Application.RegisteredFunctions` with the type text `>`. After `UNREGISTER` or the Add-ins dialog
  they are gone, and loading the add-in twice does not double them (measured).
- While a calculation thread is inside a function, Excel cannot raise "canceled". A call that waits for
  space in the queue therefore asks `xlAbort` every 50 ms, which also works in thread-safe functions.
  It only sees Esc, not other keys.

### Closing and unloading

- Requests from other programs, such as closing the workbook or `UNREGISTER`, wait for the
  pending results. The user's own Ctrl+F4 and Alt+F4 interrupt the calculation first.
- Excel calls `xlAutoClose` and then releases the DLL. Every thread must have ended by then, or
  the DLL must be kept. xllforge takes a reference of its own with `GetModuleHandleExW`
  when its first thread starts, and gives it back after joining all threads.
- Calling `xlAsyncReturn` from other threads while `xlAutoClose` runs works.

### Memory

6000 recalculations of 540 calls each: private memory of Excel was 123 MB in the second quarter
of the run and 112 MB in the last (medians), with a constant number of handles.

**The event "ended" costs memory and time in Excel itself**, in every recalculation of any workbook
while an add-in with an asynchronous function is loaded. Measured with an add-in that registers
an empty handler and nothing else (`tests/excel-probe/memory.ps1 -Events 1`):

| Handler for | Memory for each recalculation | Time for each recalculation of 2000 cells |
|---|---|---|
| None | 0 KB | 0.4 ms |
| "Canceled" | 0 KB | 0.4 ms |
| "Ended" | 26 KB | 2.4 ms |

The growth ends: after about 20,000 recalculations, private memory stayed near 340 MB up to the
100,000th, with short peaks up to 940 MB before that. In some workbooks Excel instead takes and
returns blocks of 11 MB. xllforge allocates nothing in this handler.
An add-in without an asynchronous function registers no event and is not affected.
