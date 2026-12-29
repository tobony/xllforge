# ABI notes

What has been measured, and what still needs Windows or Excel.

## x86 export names

**Status: measured with `lld-link`. UNVERIFIED with MSVC `link.exe` and in Excel.**

On `i686-pc-windows-msvc`, `extern "system"` is stdcall, so the object file symbol
is decorated: `_xf_add@16`. Excel needs `xlAutoOpen` and the registered procedure
names without decoration. On x64 there is no decoration.

The mechanism lives in `crates/xllforge/src/export.rs` only: `export_fn!` defines the
export and `exported_name` returns the name that is registered. Change both together.

| Candidate | i686 result with rustc 1.101 and `lld-link` |
|---|---|
| **A. `#[unsafe(no_mangle)]` (in use)** | Exported as `xf_add`. |
| B. `#[unsafe(export_name = "xf_add")]` | Same as A. |
| C. `export_name = "\x01xf_add"` | Does not link, on x64 either: undefined symbol. |
| D. A plus `/EXPORT:xf_add=_xf_add@16` in `.drectve` | Exported as `xf_add`, with a duplicate-export warning. Needs the argument byte count. |
| E. Module-definition file passed by the build | Not tried. Expected to work, but each function must be listed. |

A works because rustc puts this directive in an object file it generates:

```text
/EXPORT:"_xf_add@16",EXPORTAS,"xf_add"
```

The `.def` file rustc also passes is empty. Consequences:

- The linker must understand `EXPORTAS`. `lld-link` does; which `link.exe` versions
  do has not been checked. If an older one fails, try D or link with `rust-lld`.
- Only rustc 1.101 was measured. The minimum supported version (1.82) was not.

Measured on Linux with the toolchain's own `rust-lld`, both on a `no_std` probe and on
`examples/hello` (dev and release). For the latter the Windows import libraries were
replaced by empty files and linked with `/FORCE:UNRESOLVED`: its export table is
real, but the DLL cannot be loaded.

To verify on Windows, expect the plain names, with no `_` or `@`:

```text
cargo build --release -p xllforge-hello --target i686-pc-windows-msvc
dumpbin /exports target\i686-pc-windows-msvc\release\xllforge_hello.dll
```

## Layout

Compile-time assertions in `crates/xllforge-sys/src/types.rs` pass for both MSVC
targets. They also run on 64-bit Linux, but not on 32-bit Linux, where `f64` has
4-byte alignment. They have not been compared with a C compiler's output.

32-bit callers do not guarantee 8-byte alignment of an `XLOPER12` on the stack. So
`XlRef` copies arguments with an unaligned read and never forms a `&XLOPER12` to them.

## Memory ownership

- Texts and arrays are allocated by Rust and marked `xlbitDLLFree`; `xlAutoFree12` frees them.
- Other `Q` results are in memory of the calculation thread and are not freed; see below.
- Results of calls *into* Excel are always passed to `xlFree` after a successful
  call. Excel does not mark them: `xlbitXLFree` is a bit the add-in sets when it
  returns Excel-allocated memory from a function. Based on SDK documentation;
  UNVERIFIED in Excel.

## Single `Q` results

**Status: measured in 64-bit Excel 2021 (16.0.20326) on 2026-12-29. 32-bit Excel not measured**, x86
only with the mock host. Reproduce with `tests/excel-probe/scalar.ps1`, which loads
`crates/xllforge/examples/scalar_probe.rs`.

A number, boolean, error or empty value is returned in a slot that each thread overwrites with its
next result. This needs Excel to copy a result before it calls the thread's next function.

**Documentation.** [Memory management][sdk-memory] says that Excel copies the value out of a returned
`XLOPER12` before it has it freed, and shows a `static` one as correct except for thread safety.
[xlAutoFree12][sdk-free] is called on the thread that called the function, and before that thread
evaluates another cell. So the copy is finished by then. For thread safety, the documentation
[recommends][sdk-threads] thread-local memory in place of static variables.

[sdk-memory]: https://learn.microsoft.com/en-us/office/client-developer/excel/memory-management-in-excel
[sdk-free]: https://learn.microsoft.com/en-us/office/client-developer/excel/xlautofree-xlautofree12
[sdk-threads]: https://learn.microsoft.com/en-us/office/client-developer/excel/multithreaded-recalculation-in-excel

| Question | Result |
|---|---|
| `f(a)*100+f(b)`, three calls in `SUM` or `CONCAT`, `LET`, `IF`, `CHOOSE`, three nested levels | Right, and the same as with results on the heap |
| Is a nested result passed on in the add-in's memory? | No, the outer function gets a copy in Excel's memory |
| `Application.Run` | Right |
| Which thread calls `xlAutoFree12` for 100,000 results on 8 threads? | Always the one that returned the result |
| Mixed numbers, errors, texts, nested and combined calls in 100,000 cells on 8 threads, inputs changed each time | 30 million results in 300 recalculations, none wrong (`tests/excel-stress/run.ps1`) |

`Worksheet.Evaluate` called the probe's counting function twice, so use `Application.Run` to count calls.

## `FP12` arrays (type `K%`)

**Status: measured in 64-bit Excel 2021 (16.0.20326) on 2026-12-29. 32-bit Excel not
measured.** Reproduce with `tests/excel-probe/fp12.ps1`, which loads
`crates/xllforge/examples/fp12_probe.rs`.

**Results.** The SDK documentation says that Excel has no callback to free an `FP12`.
Measured:

| Question | Result |
|---|---|
| Is `xlAutoFree12` called? | No, for none of 129 results. |
| When has Excel copied a result? | Before it calls the next function on the thread: `f(a)+f(b)`, two results as arguments of one call, `LET`, and three nested levels are right although each call overwrites the previous result of its thread. 20 recalculations of three 100,000-cell results on 8 threads gave no wrong cell. |
| Does Excel read a result later? | No sign of it. Another thread overwrote a 100,000-cell result 0 to 50 ms after the function returned; no cell was wrong. |
| Is a nested result passed on in the add-in's memory? | No, the outer function gets a copy in Excel's memory. |
| Null pointer | `#NUM!` |
| NaN or infinity in a cell | `#NUM!` in that cell only; `-0.0` and denormal numbers become 0. |
| 1,048,576 x 1 | Works |
| 1,048,577 x 1, -1 x 1 | `#VALUE!` |
| 1 x 16,385, 0 x 3 | `#SPILL!` |
| **0 x 0** | **Excel crashes** (integer division by zero in EXCEL.EXE). `XlMatrix` cannot be empty. |

**Arguments.** Excel converts the cells before the call. If it cannot, the cell shows
`#VALUE!` and the function is not called:

| Argument | Received as |
|---|---|
| Number, one cell, literal | Block of that shape, 1x1 for one value |
| Empty cell, alone or in a range | 0 |
| `TRUE` | 1 |
| Text that is a number (`"5"`), as cell or literal | 5 |
| Other text anywhere in the range | Not called, `#VALUE!` |
| Error value anywhere in the range | Not called, `#VALUE!`, whatever the error was |
| Omitted, or a union of areas | Not called, `#VALUE!` |
| Whole column `A:A` | 1,048,576 x 1, not cut to the used range |

All pointers were at least 8-byte aligned. The runtime does not rely on it, because
32-bit Excel was not measured.

**Memory.** `tests/excel-soak/run.ps1` with 6,000 full recalculations of 55 matrix
formulas (up to 100,000 cells each, 8 threads): private memory of Excel was 212.5 MB
in the second quarter of the run and 183.4 MB in the last (medians).

## Callers, references and debug output

**Status: measured in 64-bit Excel 2021 (16.0.20326) on 2026-12-29. 32-bit Excel not
measured.** Reproduce with `tests/excel-probe/caller.ps1`, which loads
`crates/xllforge/examples/caller_probe.rs`.

| Call | Result |
|---|---|
| `xlfCaller` in `Q`, `Q$`, `Q#` and `QK%$` functions | Works, also on 8 threads at a time |
| ... in a cell, a defined name or a spilling formula | `xltypeSRef` of the one cell, without a sheet id |
| ... in an array formula | `xltypeSRef` of the whole range |
| ... from `Worksheet.Evaluate` | `xltypeSRef` of A1 |
| ... from `Application.Run` | `#REF!` |
| `xlSheetNm` on that reference | `[Book1]Sheet1`: the sheet being calculated, not the active one |
| `xlSheetId` on a reference | `xlretInvXloper`; it takes the name of a sheet |
| Argument of type `U`, same sheet | `xltypeSRef` |
| Argument of type `U`, other sheet or several areas | `xltypeRef` with a sheet id |
| `xlCoerce` on a `U` argument, `$` or not | Works. A cell that is not calculated yet gives an error status, and Excel calls the function again afterwards, also for volatile functions |
| `xlSheetId` and `xlCoerce` with an omitted argument (`xltypeMissing`) | **Excel crashed.** Which of the two was not determined; do not pass either |

`xlfCaller` takes 0.6 to 1.8 microseconds with `xlFree`, together with `xlSheetNm` 1.1 to 2.4.
`OutputDebugStringW` without a listener takes 6 to 8, and 40 to 52 when 8 threads call it.

**Excel identifies a registered function by its address.** If two names are registered for one
address, the type text registered last applies to both. Observed: a function of type `Q` gave
`#VALUE!` after the same code was registered as `QK%$`. This can also happen without
intention, because the linker merges functions with equal machine code. The thunks of `#[xl_fn]`
contain the worksheet name, which keeps them distinct.

## Behaviour to confirm in Excel (UNVERIFIED)

- A function returning `B` cannot return an error value. A panic there returns NaN,
  expected to show as `#NUM!`. Functions returning `Q` show `#VALUE!`.
- `xlfUnregister` followed by `xlfSetName` with only the name removes the function.
- If the user cancels closing Excel after `xlAutoClose` ran, the functions may stay
  unregistered until the add-in is loaded again.
- The Function Wizard cuts off the end of the last argument description, so two
  spaces are appended to it.

## Measured on Windows (2026-12-29)

Environment: Windows 11 VM, rustc 1.101.0, Visual Studio Build Tools 2022
(MSVC 14.44.35207, `link.exe`), Excel 2021 (16.0.20326) 64-bit.

| Check | Result |
|---|---|
| `dumpbin /exports` on the i686 hello add-in | All 13 exports undecorated (`xlAutoOpen`, `xf_add`, ...). No `.def` file or `/EXPORT` argument is needed. |
| `cargo xtask exports --forbid-decorated`, x64 and x86 | Pass |
| `cargo xtask mock-test --target all` | Pass on x64 and x86: register, calls, `xlAutoFree12`, close, no leaks |
| Real Excel 64-bit, `tests/excel-e2e/run.ps1` | 62 of 62 pass |
| `xlFree` after callbacks without `xlbitXLFree` | Works in real Excel (registration and unload succeed) |

Not measured: 32-bit Excel. The x86 build is verified only with the mock
host, which exercises the stdcall thunks, the export table and memory
ownership, but is not Excel.

## Add-ins loaded at startup

Measured with 64-bit Excel 16.0.20326 on Windows 11 with
`tests/excel-probe/startup.ps1` and `blocked.ps1`. The key is
`HKCU\Software\Microsoft\Office\16.0\Excel`.

- After ticking an XLL in the Add-ins dialog, Excel writes `Options\OPEN` =
  `/R "C:\full path\file.xll"` (`REG_SZ`) when it exits, not before.
- After unticking, the value is gone and `Add-in Manager` has a value whose name is the
  full path and whose data is empty.
- `"path"` without `/R` loads as well.
- With `OPEN1` but no `OPEN`, or `OPEN2` alone, the add-in is listed as installed but
  **not loaded**. Excel renumbers the list when it exits, so the next start works.
- If the same path is listed twice, Excel leaves only `OPEN1` when it exits. The add-in
  is then not loaded at the next start.
- An entry whose file is missing gives a message box before the first workbook opens.
- Entries added or removed by another program while Excel is running survive its exit if the
  user did not change add-ins in that session. Do not rely on it.
- A file with the mark of the web is skipped at startup without a message, and its
  entry stays. Opened as a file, it gives the "Microsoft Excel Security Notice".
- Excel started through COM automation loads none of these add-ins.
