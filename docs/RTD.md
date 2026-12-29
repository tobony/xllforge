# Real-time data

A cell with real-time data changes by itself. The add-in gets a value from somewhere, at any
time, and Excel shows it and calculates the cells that depend on it. Nobody presses F9, and
**nobody waits**: while a value is on its way, the user and other programs keep working.

- [In your functions](#in-your-functions)
- [What users see](#what-users-see)
- [Registration](#registration)
- [The contract with Excel](#the-contract-with-excel): sources and measurements

**Real-time data or an [asynchronous function](ASYNC.md)?** An asynchronous function returns once, and
Excel's calculation is not finished until then. Real-time data suits values that keep changing, and
single results that take longer than a user wants to wait.

## In your functions

Turn on the feature in `Cargo.toml`:

```toml
xllforge = { git = "https://github.com/tobony/xllforge", features = ["rtd"] }
```

Declare a source, get its value in an ordinary function, and list the source under `rtd`:

```rust
use std::time::Duration;
use xllforge::rtd::{Publisher, RtdSource, Subscription};
use xllforge::{xl_fn, XlFailure, XlValue};

static PRICES: RtdSource = RtdSource::new("price", connect);

/// Runs when a cell needs a topic that no other cell uses yet.
fn connect(topic: &[String], publisher: Publisher) -> Result<Subscription, XlFailure> {
    let item = topic[0].clone();
    publisher.spawn(move |publisher| {
        // Ends when the last cell with this topic is gone.
        while !publisher.wait(Duration::from_millis(500)) {
            publisher.set(server::price(&item));     // your code
        }
    })
}

#[xl_fn(name = "MY.PRICE", help = "Current price of an item")]
fn price(item: String) -> Result<XlValue, XlFailure> {
    PRICES.value(&[&item])
}

xllforge::addin! {
    name: "My add-in",
    functions: [price],
    diagnostics: "MY",
    rtd: [PRICES],
}
```

- **A topic** is the list of texts given to `value`. Cells with equal topics share one connection and
  always show the same value. Upper and lower case differ. A topic may have 37 texts of up to
  255 UTF-16 units. If you need more, join several with a separator.
- **Build the topic from the arguments only.** If it contained the time, for example, each update
  would connect a new topic.
- **`connect` runs on Excel's main thread**, so it must return quickly. Open slow connections on the
  thread. If `connect` itself calls `publisher.set`, the cell shows that value at once,
  otherwise `#N/A` until the first value.
- **`Publisher::set`** may be called from any thread, as often as you like. Excel fetches the
  latest value now and then; those in between are skipped and use no memory. A value equal to
  the last one does nothing.
- **Values** are numbers, texts, booleans and errors. A topic cannot hold an array; use one
  topic for each cell, or several topics in one formula.
- **Errors:** `set` takes a `Result`, and `connect` can return one. The message is in the
  [error log](ERRORS.md), and so is a panic. While a cell waits for its first value, the log says so.
  If `connect` fails, Excel does not try again until all cells with the topic are gone. If the
  failure may pass, connect successfully and publish an error instead.
- **The function must be plain:** not `thread_safe`, not `async`, not `broadcast`. Excel offers
  real-time data to none of them, and the cell shows `#VALUE!` with a message.

### Without a thread for each topic

`Publisher` can be cloned and stored. If one connection serves all topics, keep the publishers in
your own map and return a guard whose `Drop` removes the topic from it:

```rust
fn connect(topic: &[String], publisher: Publisher) -> Result<Subscription, XlFailure> {
    Ok(Subscription::new(FEED.subscribe(&topic[0], publisher)))
}
```

The guard is dropped on Excel's main thread, so it should be quick. If you start threads without
`Publisher::spawn`, they must have ended before the last guard is gone: Excel may unload their
code afterwards.

### Closing

`xlAutoClose` ends all topics and waits for the threads, for 3 seconds at most. A thread that goes on
for longer keeps the DLL in memory until Excel exits. To avoid this, use `publisher.wait`
instead of `sleep`, and give network calls a timeout.

## What users see

Measured in 64-bit Excel 2021 with `tests/excel-rtd/run.ps1`.

- **Excel fetches values every 2 seconds** at most, for all add-ins together. To change this, type
  `Application.RTD.ThrottleInterval = 500` (milliseconds) into the Immediate window of the VBA
  editor. Excel remembers it. An add-in should not change it on its own. Very small values can keep
  Excel busy all the time, as [Microsoft warns][faq].
- **Waiting costs nothing.** With 500 cells waiting for their first value and 20 topics changing, the
  calculation state was "done", and another program could write, calculate and read in 3 ms
  (median of 2000; the longest took 0.2 s). The user could type into cells meanwhile.
- **Other programs must be ready to try again.** For a moment while it fetches values, Excel rejects
  calls through COM with "Call was rejected by callee" (`0x80010001`), as it also does while a cell is
  edited. With an interval of 100 ms this happened to 1 of 400 calls, with the default of 2 seconds to 1 of
  20,000, and never without live topics. The next try worked within 12 ms. Programs can use an
  `IMessageFilter` that repeats the call; `tests/excel-rtd-common.ps1` has one. This does not concern VBA
  macros in Excel, which do not call from outside.
- **While a cell is being edited, no cell changes.** Updates continue up to half a second after Enter.
- **With manual calculation, cells change only with F9**, and then show the latest value.
- **A saved workbook continues by itself** when it is opened, also in another Excel, if the add-in
  is loaded first. If it is loaded later, press Ctrl+Alt+F9.
- **When the add-in is unloaded**, its cells show `#VALUE!`, like those of all functions that are gone.
  They do not keep a number that looks alive. With manual calculation this happens at the next F9.
- `RTD("xllforge.<package>",,"<source>",...)` in a cell works too, without the function.

## Registration

Excel creates real-time data servers through COM, and looks them up in the registry. xllforge does
this **without administrator rights and without anything to install**:

| Key under `HKCU\Software\Classes` | Content |
|---|---|
| `xllforge.<package>` | Value `xllforge`: path of the add-in |
| `xllforge.<package>\CLSID` | The class |
| `CLSID\{...}` | Value `xllforge`: path of the add-in |
| `CLSID\{...}\InprocServer32` | Empty |

- `xlAutoOpen` writes the keys, and `xlAutoClose` removes them. Several Excels can share them: the last
  one removes them. If they are missing, the next use writes them again.
- The keys are volatile. After a crash they stay until the user signs out, do no harm, and are
  replaced by the next start. `uninstall.cmd` also removes them.
- **The keys contain nothing that can be started.** The class itself exists only inside the
  Excel that has loaded the add-in, so no other program can load the add-in through them.
- Letters and digits of the package name form the ProgID. The class is computed from it, so it is
  the same on every computer. A second copy of the add-in in the same Excel gets the suffix `.2`.
- A key with this name that is not from xllforge is not touched, and cells show an error with a
  message.
- **Excel run as administrator:** Windows can [ignore entries of the user][hkcr] there. Then cells
  show `#N/A`, and the error log says that Excel has not connected the data. Not tested.

### Why this way

| Approach | Verdict |
|---|---|
| **Class object of the process** (`CoRegisterClassObject`) and the keys above | **In use.** No exports, no path that Windows could load, and it ends with the process |
| `DllGetClassObject` exported by the XLL, with its path in `InprocServer32` | The usual way for a DLL. Any program could load the add-in outside Excel, and a crash leaves entries that point to the file. Every add-in gets two more exports |
| Entries only during the first call, with a new random name each time, as in [Excel-DNA][dna] and [xlfn] | No trace in the registry. But Excel stores the name in workbooks, so a saved cell cannot connect again by itself |
| No registry at all | Not possible: Excel does not ask for the class without the entries (measured) |

## The contract with Excel

Sources: Microsoft's documentation of [IRtdServer][server] and [IRTDUpdateEvent][event], its
[RTD FAQ][faq] for Office XP, the type library in `EXCEL.EXE`, the implementations in [xlfn] and
[Excel-DNA][dna], and measurements in 64-bit Excel 2021 (16.0.20326) on 2026-12-29 with
`tests/excel-probe/rtd.ps1`. **32-bit Excel was not measured.** For x86, a unit test plays Excel: it
finds the server through the registry and calls it through COM.

[server]: https://learn.microsoft.com/en-us/office/vba/api/excel.irtdserver
[event]: https://learn.microsoft.com/en-us/office/vba/api/excel.irtdupdateevent
[faq]: https://learn.microsoft.com/en-us/previous-versions/office/developer/office-xp/aa140060(v=office.10)
[throttle]: https://learn.microsoft.com/en-us/office/vba/api/excel.rtd.throttleinterval
[beat]: https://learn.microsoft.com/en-us/office/vba/api/excel.irtdserver.heartbeat
[interval]: https://learn.microsoft.com/en-us/office/vba/api/excel.irtdupdateevent.heartbeatinterval
[connect]: https://learn.microsoft.com/en-us/office/vba/api/excel.irtdserver.connectdata
[refresh]: https://learn.microsoft.com/en-us/office/vba/api/excel.irtdserver.refreshdata
[restart]: https://learn.microsoft.com/en-us/office/vba/api/excel.rtd.restartservers
[callback]: https://learn.microsoft.com/en-us/office/client-developer/excel/calling-into-excel-from-the-dll-or-xll
[hkcr]: https://learn.microsoft.com/en-us/windows/win32/sysinfo/hkey-classes-root-key
[xlfn]: https://github.com/nakashima-hikaru/xlfn/blob/main/guide/src/rtd.md
[dna]: https://github.com/Excel-DNA/ExcelDna/blob/master/Source/ExcelDna.Integration/ExcelRtd.cs

### Interfaces

Read from Excel's type library. Both are dual interfaces: slots 0 to 2 are `IUnknown`, 3 to 6
`IDispatch`. All methods return an `HRESULT` and are stdcall, which only matters on x86. A slot is
8 bytes on x64 and 4 on x86.

| Slot | Number | `IRtdServer` `{EC0E6191-DB51-11D3-8F3E-00C04F3651B8}` |
|---|---|---|
| 7 | 10 | `ServerStart(IRTDUpdateEvent*, long* result)` |
| 8 | 11 | `ConnectData(long topic, SAFEARRAY(VARIANT)* strings, VARIANT_BOOL* getNewValues, VARIANT* result)` |
| 9 | 12 | `RefreshData(long* topicCount, SAFEARRAY(VARIANT)* result)` |
| 10 | 13 | `DisconnectData(long topic)` |
| 11 | 14 | `Heartbeat(long* result)` |
| 12 | 15 | `ServerTerminate()` |

| Slot | Number | `IRTDUpdateEvent` `{A43788C1-D91B-11D3-8F39-00C04F3651B8}` |
|---|---|---|
| 7 | 10 | `UpdateNotify()` |
| 8, 9 | 11 | `HeartbeatInterval`, get and put |
| 10 | 12 | `Disconnect()` |

### Calls

| Question | Answer (measured, unless a source is given) |
|---|---|
| How does Excel find the server | ProgID, then class. **It creates the server only if `CLSID\{...}\InprocServer32` exists**, but the key may be empty. Then it uses the class object of the process |
| Which interface does it use | It asks for `IRtdServer`, but **calls every method with `IDispatch::Invoke`**, after `GetIDsOfNames` with the name of the method. `GetTypeInfo` is never called |
| Arguments of `Invoke`, in natural order | `ServerStart`: `VT_DISPATCH`. `ConnectData`: `VT_I4`, `VT_ARRAY\|VT_VARIANT` by value, `VT_BOOL\|VT_BYREF`. `RefreshData`: `VT_I4\|VT_BYREF`. `DisconnectData`: `VT_I4`. No named ones |
| Which thread | Always the main thread |
| When is `ConnectData` called | During `xlfRtd`, so its result is the first result of the function. For topics in a workbook when it is opened, before any function is calculated; `getNewValues` is false then |
| Texts of a topic | One-dimensional array of `VT_BSTR`. `"a"` and `"A"` are different topics. Longest text: 255 UTF-16 units |
| Number of texts | **38 with the name of the source. With 39, Excel shows `#N/A` and does not call the server**, also for `RTD` in a cell. Its documentation says 253 |
| Result of `RefreshData` | [Two-dimensional][refresh]: element (0, i) is the number of a topic, (1, i) its value. **The numbers must be `VT_I4`.** With `VT_R8`, Excel ignores the values without a message |
| Values | `VT_R8`, `VT_BSTR` (32,767 units arrive), `VT_BOOL`, `VT_ERROR` with the codes of `CVErr`, `VT_EMPTY`, which shows as 0 |
| After `RefreshData` | Excel calculates the cells whose topics were in the array |
| `DisconnectData` | After the calculation in which no cell asked for the topic any more. After the last one comes `ServerTerminate`, then the last `Release`. A new topic creates a new server |
| `Heartbeat` | [Only if][beat] there was no `UpdateNotify` for the interval, which is [at least 15 s][interval]. Never seen here |
| `xlfRtd` and threads | Not for thread-safe functions, and like most callbacks [only while Excel calls a function][callback] of the add-in |

### Notifying Excel

- `UpdateNotify` only says that there is something. Excel [fetches it when it is ready][faq]: after the
  [interval][throttle], and not during a dialog, an edit or a calculation.
- Excel passes the `IRTDUpdateEvent` to its main thread, and COM does not allow to call it directly from
  another one. The documentation does not promise an exception. So xllforge has an invisible
  message window on the main thread. `Publisher::set` stores the value and posts one message, unless
  one is on its way; the window calls `UpdateNotify`.
- If Excel has not fetched the values after a second, it is notified again. It did not need that in any
  measurement, but a lost notice would stop all updates.
- **`Disconnect` is not used.** It makes Excel end the server, but afterwards Excel did not create
  another one for this ProgID. The method [`RestartServers`][restart] is documented for that, but only
  users and macros can call it.

### Closing and unloading

- When a workbook or Excel is closed, Excel disconnects the topics itself, before or after
  `xlAutoClose`.
- **When only the add-in is unloaded, Excel keeps the server and all topics** until the cells are
  calculated. So xllforge ends the sources, gives all topics an error and notifies Excel. Excel
  calculates the cells, finds that the function is gone, and ends the server.
- Until then the DLL must stay in memory, so in this case xllforge keeps it **until Excel exits**, and the
  file stays locked. To replace the file without closing Excel, delete the formulas first.
- If the add-in is loaded again before that, Excel does not connect the topics it still has. xllforge
  remembers them and connects its sources to them.

### Rates and memory

4 threads published 14 million texts a second in all, and 100 topics changed 50 times a second, with
an interval of 100 ms, for 2 minutes. No value was torn or older than the one before. Private memory
of Excel in the last quarter of the run was between 3 MB lower and 1 MB higher than in the second (medians,
three runs).
