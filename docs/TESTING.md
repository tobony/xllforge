# Testing

Four layers, from fastest to most realistic. A failure in one makes the later ones
pointless, so run them in order.

| Layer | Needs | Finds |
|---|---|---|
| 1. Unit tests | Any OS | Wrong conversions, type texts, parsing |
| 2. Target checks | Any OS | Wrong struct layouts on x64 or x86 |
| 3. Mock host | Windows | Missing exports, wrong calling convention, leaks, escaping panics |
| 4. Real Excel | Windows and Excel | Wrong assumptions about Excel |

## 1. Unit tests

```text
cargo test --workspace
cargo test -p xllforge      # without the features async and rtd, which the hello add-in turns on
```

On Windows, they include a test that plays Excel for real-time data: it finds the server through the
registry and calls it through COM, for x64 and x86.

## 2. Target checks

The layout assertions run at compile time, so no Windows linker is needed.

```text
cargo check --workspace --target x86_64-pc-windows-msvc
cargo check --workspace --target i686-pc-windows-msvc
```

## 3. Mock host

```text
cargo xtask mock-test [--release] [--target x64|x86|all]
```

This builds the hello add-in and `xll-mock-host`, runs the host and compares its
output, first without and then with the features `async` and `rtd`, then under load from 8
threads. 64-bit Windows runs both targets.

`xll-mock-host` is a small fake Excel. It exports `MdCallBack12`, loads the XLL,
calls `xlAutoOpen` and then the functions named on the command line:

```text
xll-mock-host hello.xll --call XF.ADD 2 3 --call XF.SUM "[1,2;3,4]" --close
```

The command line and the basic events are specified in [DESIGN.md](DESIGN.md).
Details beyond that contract:

- `free` carries the running total of `xlAutoFree12` calls.
- `leaks` is always the last event of a completed run. `count` is host memory the
  add-in never passed to `xlFree`; `registered` is functions still registered.
- `unregister` reports each `xlfUnregister`. `unhandled` reports a callback the host
  does not implement; the add-in gets `xlretInvXlfn`.
- `xlfCaller`, `xlSheetNm`, `xlSheetId` and `xlCoerce` on references work for the one sheet that
  the calls fill. Passing a missing value to `xlCoerce` is an `error`; real Excel crashes.
- `mock-test` replaces times and source locations before it compares.
- `error` makes the exit code 1; the remaining calls still run. Wrong usage exits
  with 2 before anything is loaded.
- Arguments left out arrive as missing. In arrays, an empty cell is an empty value.
- A null result pointer and a NaN or infinite `B` result or `K%` cell show as `#NUM!`.
- There is no `free` event for `K%` results. A `K%` result with impossible dimensions is
  an `error`; real Excel may crash on it.

The host is stricter than Excel: it marks strings it returns with `xlbitXLFree`, which Excel does
not do, and these are errors:

- freeing foreign memory,
- answering an asynchronous call twice, or not before `xlAutoClose` returns,
- any callback after `xlAutoClose`, and any but `xlAsyncReturn` on a thread of the add-in.

Passing here does not prove that Excel agrees. The host encodes our understanding of
Excel, which is why layer 4 exists.

## 4. Real Excel

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File tests\excel-e2e\run.ps1 -XllPath dist\win-x64\xllforge-hello.xll
```

Add `-Visible` to watch. The XLL must match the bitness of Excel, not of Windows.

The script starts its own Excel process and only ever closes that one. It needs an
interactive session in which Excel has been started and activated once. The last line
of output is a JSON summary, and the exit code is 0 only if everything passed.

It uses `Range.Formula2`, so it needs an Excel version with dynamic arrays.

More scripts drive real Excel. They are not part of the regression run:

| Script | Purpose |
|---|---|
| `tests\excel-soak\run.ps1 -XllPath <xll>` | Recalculates matrix formulas 600 times (`-Recalculations`) and fails if Excel's memory keeps growing |
| `tests\excel-errors\run.ps1 -XllPath <xll>` | Error log: order after edits, 20,000 failing cells on all threads, memory, renamed workbook, debug output. Close DebugView first |
| `tests\excel-stress\run.ps1 -XllPath <xll>` | Checks each of 100,000 cells after each of 200 recalculations on all threads, with numbers, errors and texts mixed. Finds results that were overwritten too early |
| `tests\memory-trend.ps1` | Tests the memory check itself with recorded and artificial series. Needs no Excel |
| `tests\excel-async\run.ps1` | Asynchronous functions, see below |
| `tests\excel-rtd\run.ps1` | Real-time data, see below |
| `tests\install-e2e\run.ps1` | Install and uninstall, see below |
| `tests\intellisense-e2e\run.ps1` | Argument help with the real Excel-DNA IntelliSense, see below |
| `tests\excel-perf\run.ps1` | Benchmark, see [PERF.md](PERF.md) |
| `tests\excel-probe\scalar.ps1` | Measures the parts of a call for one cell and when Excel copies its result, for [PERF.md](PERF.md) and [ABI-NOTES.md](ABI-NOTES.md) |
| `tests\excel-probe\memory.ps1 -Formula <formula>` | Records Excel's memory over any number of recalculations, with or without an add-in |
| `tests\excel-probe\fp12.ps1` | Measures how Excel treats `FP12` values, for [ABI-NOTES.md](ABI-NOTES.md). `-InvalidHeaders` crashes the Excel it started |
| `tests\excel-probe\caller.ps1` | Measures `xlfCaller` and reference arguments, for [ABI-NOTES.md](ABI-NOTES.md) |
| `tests\excel-probe\async.ps1` | Measures asynchronous functions, events and interrupts, for [ASYNC.md](ASYNC.md). Uses the keyboard. The section `never` hangs its Excel on purpose, which is killed 7 minutes after the start |
| `tests\excel-probe\rtd.ps1` | Shows each call of Excel to a real-time data server, for [RTD.md](RTD.md) |
| `tests\excel-probe\startup.ps1 -XllPath <xll>` | Measures how Excel stores and reads its list of add-ins |
| `tests\excel-probe\blocked.ps1 -XllPath <xll>` | Shows how Excel treats a downloaded XLL |

The benchmark, `excel-async`, `excel-rtd` and the `scalar`, `fp12`, `caller`, `async` and `rtd` probes need an example DLL built first; the head of each script has the command.
All scripts share `tests\excel-common.ps1`, which starts and closes Excel.

### Memory checks

`excel-soak`, `excel-errors`, `excel-async` and `excel-rtd` share `Test-MemoryTrend` of
`tests\excel-common.ps1`. It drops the first quarter of the samples and takes the median of the slopes between
all pairs of the others (Theil-Sen). The test fails if this trend adds more than 40 MB in the rest of the run.

Earlier versions compared the medians of two quarters with a limit of 10 MB. In `excel-errors` this failed in 3
of 24 runs without any leak: with the calculation event of the feature `async`, Excel takes and returns blocks
of 11.3 MB (see [ASYNC.md](ASYNC.md#memory)), and one block was enough. Evidence:

- The same test without the optional features: 102 MB from the first to the last of 4000 recalculations, with
  80 million failures. With an empty event handler added, the blocks are back.
- Over the 24 recorded runs, the trend was between -29 and +13 MB. With an artificial leak of 32 bytes for each call, the
  smallest allocation there is, it was at least +60 MB. The test now runs twice as long, which doubles the
  effect of a leak.
- An add-in that really leaks 16 bytes for each failure fails with +197 MB.
- Afterwards, 24 of 24 runs passed, with trends between -4 and +10 MB.

So a new memory check needs enough work: the smallest leak worth finding must add far more than the limit.
A single step, however large, is not a trend and does not fail the test.

## Asynchronous functions

```powershell
cargo xtask build --release --target x64
cargo build --release -p xllforge --features async --example async_check --target x86_64-pc-windows-msvc
powershell -NoProfile -ExecutionPolicy Bypass -File tests\excel-async\run.ps1
```

This takes about 6 minutes: results and errors, 1000 pending calls, a full queue, interrupts with Esc
and by typing, closing the workbook, unloading the add-in and closing Excel while calls are
pending, five times each, and memory. `-Only unload,exit` runs single sections.

**It presses keys. Leave mouse and keyboard alone, and the desktop unlocked.** Excel does not answer
other programs while results are pending, so this state can only be reached and left like a
user does it. A watchdog kills the Excel of the test if it hangs for 10 minutes.

## Real-time data

`tests\excel-e2e\rtd.ps1` checks `XF.TICK` and is part of the regression run. The thorough test takes
about 5 minutes:

```powershell
cargo build --release -p xllforge --features rtd --example rtd_check --target x86_64-pc-windows-msvc
powershell -NoProfile -ExecutionPolicy Bypass -File tests\excel-rtd\run.ps1
```

It covers updates without recalculation, shared topics, working while 500 cells wait, publishing without a
pause for 2 minutes, saved workbooks, a crash, two Excels, and five times each closing the workbook,
unloading the add-in and quitting Excel with live topics. `-Only unload,exit` runs single
sections. **The section `working` presses keys.**

The scripts change Excel's interval for real-time data and restore it. They fail if an
entry is left in the registry.

## Installer

On Windows, `cargo test -p cargo-xllforge` runs the real install scripts with a temporary
`APPDATA`, a stand-in for Excel and the registry key of an Office version that does not
exist. It needs no Excel, so it runs in CI for both bitnesses. It is skipped while Excel is running.

The full check needs 64-bit Excel, closed, and takes some minutes:

```powershell
cargo xtask package
powershell -NoProfile -ExecutionPolicy Bypass -File tests\install-e2e\run.ps1
```

It installs from the release zips, starts `excel.exe` like a user does, attaches to that
process and evaluates `=XF.ADD(2,3)`. It also covers upgrade, other add-ins, wrong bitness,
running Excel, the mark of the web and the developer commands. At the end it restores
Excel's list of add-ins and fails if anything is different.

## Argument help while typing

`cargo test -p cargo-xllforge` covers the output of `describe`, and `mock-test` compares it
with the registrations of both builds. The full check needs 64-bit Excel, closed, the
internet and an unlocked desktop, and takes about two minutes:

```powershell
cargo xtask build --release --target x64
powershell -NoProfile -ExecutionPolicy Bypass -File tests\intellisense-e2e\run.ps1
```

It downloads the official parser and add-in of Excel-DNA IntelliSense 1.9.0 to a temporary
folder, and stops if their SHA-256 is not the recorded one. Then it

- reads the description file with that parser and compares it with the events of the mock host,
- loads both add-ins into Excel, in both orders, and checks the log of the IntelliSense add-in,
- types `=XF.ADD(2,` and reads the tooltip from the screen. The tooltip is a picture without
  text for UI Automation, so this uses the text recognition of Windows, which must include
  English. Only letters and digits are compared,
- repeats this without the description file, where no tooltip may appear, and compares with
  Excel's own Function Arguments dialog.

**Leave mouse and keyboard alone while it runs.** It types only while its own Excel has the
focus and fails otherwise. `-XllPath` tests another add-in, `-Screenshots <folder>` keeps
the pictures. Nothing is registered, and all downloads are deleted.

## Everything on a Windows VM

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\vm-build.ps1 -Excel
```

This pulls, builds both targets, checks exports, version information and descriptions, and runs
layer 3. With `-Excel` it
also runs layer 4, including real-time data, with the XLL that matches the installed Office. `-NoPull` tests the
working tree as it is.

## The `cargo xllforge` tool

`cargo test -p cargo-xllforge` creates an add-in in the temporary directory and runs
its test. On Windows it also builds the `.xll` and looks for the version information.

The full check on Windows installs the tool from the checkout into the user profile,
then creates, builds, checks and packages an add-in outside the repository:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File tests\tool-e2e\run.ps1 -Excel -Thumbprint <sha1>
```

`-Excel` loads the result in 64-bit Excel. `-IntelliSense` runs the check of argument help. `-Thumbprint` signs it with a certificate
from the Windows store, which may be [self-signed](RELEASING.md). All are optional.

To try a single function of any add-in in real Excel:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File tests\excel-e2e\run.ps1 -XllPath dist\win-x64\demo.xll -Formula "=DEMO.ADD(2,3)" -Expected 5
```

## CI

`.github/workflows/ci.yml` runs formatting, Clippy and layers 1 to 3 for both targets, with
and without the features `async` and `rtd`.
Layer 4 is manual, because GitHub's runners have no Excel.
