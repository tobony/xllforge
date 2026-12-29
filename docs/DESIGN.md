# xllforge design contract

xllforge builds native Excel XLL add-ins in Rust. Scope: worksheet
functions (UDFs) for 32-bit and 64-bit desktop Excel on Windows, MSVC targets.
Async UDFs and RTD were added to the plan on 2026-12-29 (see
`docs/ROADMAP.md`); each must stay an opt-in Cargo feature so the default
build keeps the small synchronous core. Out of scope: ribbon, task panes,
object handles.

Guiding rule: keep it small enough for one maintainer. All `unsafe` lives in
`xllforge-sys` and in clearly marked boundary modules of `xllforge`. User
add-in code must compile under `#![forbid(unsafe_code)]` once the macro exists.

## Reference material (read, do not vendor wholesale)

- `/tmp/xlcall24.h`: Microsoft XLCALL.H (ABI ground truth). Do NOT copy this
  header into the repository; constants and layouts are facts and may be
  re-expressed in Rust.
- `/tmp/xll-review/xlfn` (MIT OR Apache-2.0): `crates/xlfn-sys` has verified
  layouts for both MSVC targets.
- `/tmp/xll-review/xll-rs` (MIT OR Apache-2.0): small runtime.
- Any code adapted from these must be credited in `NOTICE`.

## ABI facts (verified against xlfn-sys and XLCALL.H)

- `XLOPER12`: size 32, align 8, `xltype` at offset 24 on BOTH
  `x86_64-pc-windows-msvc` and `i686-pc-windows-msvc`.
- `xltypeStr`: pointer to UTF-16 buffer whose first `u16` is the length
  (counted, not NUL-terminated, max 32767).
- `xltypeMulti`: `lparray` is row-major, `rows: i32`, `columns: i32`.
- `xlbitDLLFree` (0x4000) on a returned XLOPER12 makes Excel call
  `xlAutoFree12`. `xlbitXLFree` (0x1000) marks Excel-owned memory that the
  add-in releases with `xlFree`.
- Calls into Excel go through `MdCallBack12`, found with
  `GetProcAddress(GetModuleHandleW(NULL), "MdCallBack12")`:
  `int PASCAL MdCallBack12(int xlfn, int coper, LPXLOPER12 *rgpxloper12, LPXLOPER12 xloper12Res)`.
  `PASCAL` is `stdcall` on x86, so use `extern "system"`.
- Every function Excel calls uses `extern "system"`.
- x86 export names: stdcall decoration (`_xlAutoOpen@0`) must NOT reach the
  export table for the `xlAuto*` entry points; Excel looks up the plain name.
  Measured (rustc 1.101, MSVC link.exe 14.44): a plain `no_mangle`
  `extern "system"` function in a `cdylib` is exported undecorated on
  `i686-pc-windows-msvc`. See `docs/ABI-NOTES.md`.
- Excel does not set `xlbitXLFree` on callback results; the add-in calls
  `xlFree` after every successful callback that returns a value.

## Crates

| Path | Crate | Role |
|---|---|---|
| `crates/xllforge-sys` | `xllforge-sys` | `#[repr(C)]` types, constants, compile-time layout asserts, `excel12v`. No dependencies. Types compile on every OS; the `MdCallBack12` lookup is `cfg(windows)`. |
| `crates/xllforge` | `xllforge` | Safe values and conversions, registration table, `xlAuto*` lifecycle, return-memory ownership, panic guard. Re-exports the macro. |
| `crates/xllforge-macros` | `xllforge-macros` | `#[xl_fn]` (phase 4). |
| `crates/xllforge-build` | `xllforge-build` | Build-script helper: writes a `.res` file with VERSIONINFO and links it into the `cdylib`. No dependencies, no `rc.exe`. |
| `crates/xllforge-host` | `xllforge-host` | The fake Excel as a library: loads an XLL, answers callbacks, reports JSON events. Shared by the mock host and the tool. No dependencies, not even `xllforge-sys`. |
| `crates/cargo-xllforge` | `cargo-xllforge` | `cargo xllforge new/build/describe/exports/package/install/uninstall/sign` for any add-in project. Depends only on `xllforge-host`; `src/json.rs` reads `cargo metadata`. |
| `examples/hello` | `xllforge-hello` | Example add-in, `cdylib`. |
| `tools/mock-host` | `xll-mock-host` | Command line of `xllforge-host`, for ABI tests without Excel. |
| `xtask` | `xtask` | `mock-test`, plus the commands of `cargo-xllforge` with the hello add-in as the default. |

## Phase 1 public surface (manual registration)

```rust
// examples/hello/src/lib.rs
use xllforge::{FunctionSpec, Registry};

pub extern "system" fn xf_add(a: f64, b: f64) -> f64 { a + b }

xllforge::addin! {
    name: "xllforge hello",
    functions: [
        FunctionSpec::new("xf_add", "XF.ADD")   // (exported procedure, worksheet name)
            .type_text("BBB$")                  // return B, args B B, thread-safe
            .args("a,b")
            .category("xllforge")
            .help("Adds two numbers"),
    ],
}
```

- `addin!` generates the exported `xlAutoOpen`, `xlAutoClose`, `xlAutoAdd`,
  `xlAutoRemove`, `xlAutoFree12`, `xlAddInManagerInfo12`.
- `xlAutoOpen` calls `xlGetName` for the module path, then `xlfRegister` once
  per `FunctionSpec`, and frees Excel-owned results with `xlFree`.
- `xlAutoClose` unregisters what was registered (`xlfUnregister` with the
  stored register id; also the documented `xlfSetName` cleanup).
- Every exported entry point is wrapped in `catch_unwind`; a panic never
  crosses the FFI boundary.
- The user function must be exported under exactly the procedure name given
  to `FunctionSpec::new` (phase 1: user writes the export attribute by hand;
  phase 4: the macro does it).

## Phase 3 value model

- `XlValue` (owned): `Num(f64)`, `Str(String)`, `Bool(bool)`, `Err(XlError)`,
  `Int(i32)`, `Missing`, `Nil`, `Multi(XlArray)`.
- `XlError`: `Null, Div0, Value, Ref, Name, Num, NA, GettingData`.
- `XlArray`: rows, cols, row-major `Vec<XlValue>`.
- `XlMatrix`: rows, cols, row-major `Vec<f64>`. Never empty and never larger than
  a worksheet, because Excel crashes on a 0x0 `FP12`.
- `FromXl` (borrowing from `&XLOPER12`) and `IntoXl` traits for `f64`, `bool`,
  `i32`, `String`, `Option<T>` (missing/nil -> `None`), `Vec<f64>`,
  `Vec<Vec<f64>>`, `XlMatrix`, `XlValue`, `Result<T, XlError>`. As a result,
  `Result<T, E>` works for every `E: Into<XlFailure>`.
- Returning `Q` with a payload (text or array): the boundary allocates the result XLOPER12
  and its payload on the heap, sets `xlbitDLLFree`, and `xlAutoFree12`
  reconstructs and drops it.
- Returning `Q` without a payload (number, boolean, error, empty): `boundary::Function` writes the
  XLOPER12 to a per-thread slot (`raw::into_result`) and does not set `xlbitDLLFree`, because
  Excel's call of `xlAutoFree12` takes 3 times as long as the call of the function
  (`docs/PERF.md`). The slot is written last, after the user's function, so a nested call
  cannot overwrite it. `xlAutoFree12` ignores values without the bit. Never return memory with a
  payload this way, and never a `static`: threads would share it.
- The free function `boundary::value` still allocates every result. Its results may be kept side
  by side, for example as arguments in tests.
- Returning `K%`: Excel has no way to give an `FP12` back, so this uses
  a per-thread return buffer as well (`src/fp12.rs`). A result is copied into
  the buffer of the current thread and stays valid until that thread returns its
  next `K%` result. Arguments are copied before the user's function runs, so
  nothing reads the buffer while it is overwritten. Each thread keeps its last
  buffer until it ends; one above 1 MiB is replaced when a result needs less
  than a quarter of it. Evidence: `docs/ABI-NOTES.md`.
- Arguments registered as `Q` (values, never references). `FromXl` takes an
  `XlRef<'_>` so the trait is safe to implement.
- Type-text rule used by `#[xl_fn]`: if every parameter and the return type are
  `f64` or `XlMatrix`, each `f64` is `B` and each `XlMatrix` is `K%` (fast path,
  Excel coerces). Otherwise every argument and the return are `Q` and xllforge
  converts: text is never parsed as a number, and a failed conversion is
  `#VALUE!`. `Result<f64, _>` and `Result<XlMatrix, _>` are therefore `Q`.
  Hand-written thunks may still mix the types.
- A panic in a function returning `B` returns NaN and one in a function returning
  `K%` returns null (Excel shows `#NUM!` for both); a panic in a `Q` function
  returns `#VALUE!`.
- `#[xl_fn(broadcast)]` applies a function of `f64` to every cell in one call.
  Arguments and result are `Q`, not `K%`: with `K%`, one text or error cell makes
  Excel reject the whole range, and a result can only show `#NUM!`. With `Q`, each
  cell shows what the function filled down as `Q` would show. Shape rule: single
  values and 1x1 ranges combine with every cell, all other arguments must have
  equal shapes, anything else is one `#VALUE!`. The cells are written directly as
  XLOPER12, without an `XlValue` for each.

## Phase 4 macro

```rust
#[xl_fn(name = "XF.ADD", category = "xllforge", help = "Adds two numbers", thread_safe)]
fn add(a: f64, b: f64) -> f64 { a + b }
```

Generates the `extern "system"` export thunk, argument conversion, panic
guard, error mapping, and a hidden `XlFunction` companion that yields the
`FunctionSpec`. There is no life-before-main registration: `addin!` lists the
function paths (`functions: [add, hello]`). A function left out of that list
is exported but not registered. Options: `name`, `export` (procedure name,
default `xf_<fn>`), `category`, `help`, `thread_safe`, `volatile`,
`broadcast`, `async`, `args(a = "...")`.
User crates compile under `#![forbid(unsafe_code)]`. Details: `docs/MACRO.md`.

## Error log

User guide: `docs/ERRORS.md`. Code: `failure.rs`, `errors.rs`, `diagnostics.rs`, `host.rs`.

- `XlFailure` is an `XlError` plus a message. `boundary::Function` knows the worksheet name
  and records failures; the free functions in `boundary` (`value`, `number`, ...) keep their
  signatures and do not record.
- The log is one `Mutex<VecDeque>` per add-in, bounded by `error_log` (default 1000, at most
  100,000) and 500 characters per message. The time is taken under the lock, so the order
  of the entries is the order of their times. Recording runs under the panic guard, and only when
  a call fails.
- The panic message comes from the payload. The location comes from a panic hook that
  `xlAutoOpen` installs once and that calls the previous hook. The hook belongs to the
  add-in's own copy of the standard library.
- An error value found in an argument is passed on and not recorded, so that the log
  keeps causes.
- The caller is `xlfCaller`, then `xlSheetNm` for the name and `xlSheetId` for the identity,
  all allowed in thread-safe functions. Entries are matched by sheet id, because the name
  changes when a workbook is saved. If a call fails, the entry has no cell.
- `LASTERROR` is registered as `QU!`. `U` passes the reference. It calls `xlCoerce` on it: for a
  cell that is not calculated yet this fails with `xlretUncalced`, and Excel calculates the
  cell and calls again. So the result is current for a referenced cell. A cell without an
  error gives an empty text, because an old message would mislead.
- Both functions are volatile, since nothing else tells Excel that the log has
  changed. They run on the main thread and never record their own errors.
- `ERRORS` returns a fixed number of rows. A spilled range that grows later could become
  `#SPILL!` just when it is needed.
- `OutputDebugStringW` costs 6 microseconds, and 50 when eight threads call it, even if nobody
  listens. So the runtime first checks for a debugger or the `DBWIN_BUFFER` of a viewer
  (0.3 microseconds).
- Recording is always on, `diagnostics` is opt-in. Neither adds a dependency.

## Asynchronous functions

User guide, sources and measurements: `docs/ASYNC.md`. Code: `src/asynchronous.rs`, only with the
feature `async`.

- Without the feature nothing of it is linked. An add-in without it, built before and after this
  was added, differs only in time stamps and line numbers. `addin!` cannot see the features of
  `xllforge`, so the exports come from the macro `__async_exports!`, which is empty without it.
- The functions are blocking ones on `std` threads, not futures: Rust has no executor in its
  standard library, and libraries with blocking calls are the common case.
- `Answer` is the duty to answer a handle. Dropping it sends `#VALUE!`, so no path can forget
  it. Excel would wait forever.
- A full queue makes the calculation thread wait. The alternative, an error in the cell, would make
  results depend on the load. The wait polls `xlAbort`.
- All calls between two cancellations share one token. Queued calls are answered with `#N/A` in
  the event handler; running ones answer when they return.
- `xlAutoClose` first ends the pool, then unregisters, then clears the log. After its limit of
  3 s, a flag under the lock keeps late results from Excel, and the reference to the
  DLL is not given back.
- The threads start with the first call. So `cargo xllforge describe` starts none.
- The error log needs the calling cell, which only the thread of Excel can ask for. This costs
  about 2 microseconds for each call, also for those that succeed. `error_log: 0` avoids it.

## Real-time data

User guide, sources and measurements: `docs/RTD.md`. Code: `src/rtd.rs` (API), `src/rtd/hub.rs` (topics,
no unsafe code, tested on every OS) and `src/rtd/com.rs` with `com/windows.rs` (COM, window, registry),
only with the feature `rtd`.

- Without the feature nothing of it is linked: the hello add-in built before and after has the same
  size, exports and imports. With it, there are no new exports either, because the class
  object is registered with the process instead of `DllGetClassObject`.
- The interfaces are written by hand, with asserts for size and slots on both targets. Excel uses the
  late-bound half (`Invoke`), so both halves work; `Invoke` unpacks the arguments and calls
  the methods in the table.
- All state is in statics, and COM objects are handles to it. Every object and reference held
  by others is counted. `xlAutoClose` gives the reference to the DLL back only if the count is 0
  and all threads and publishers are gone.
- Only the main thread calls Excel's object. Other threads post a message to a window. The
  alternatives, the global interface table or a thread of our own with COM, need more code and can block.
- A topic keeps its latest value only. So memory depends on the number of topics, not on the rate.
- The ProgID and the class are the same everywhere, because Excel stores the ProgID in workbooks and connects
  their topics before it calculates. So a topic must say all that is needed to connect it, and
  sources are listed in `addin!` and found by name.
- `RtdSource::value` is a safe function that calls Excel. It refuses unless the current thread is the main
  thread and inside a function that Excel has called. The author's code that runs in calls through COM does
  not count as such.
- Closing with live topics: an empty hub takes over their numbers, shows errors and notifies Excel. The
  next `xlAutoOpen` takes them over from it.
- `xlAutoOpen` writes to the registry only if COM runs on its thread. So `cargo xllforge describe` and
  the mock host leave no trace.

## Build tool and version information

- `cargo-xllforge` is a binary and a library. The library exists for `xtask` only
  and is not a stable API. Commands and options: `docs/TOOL.md`.
- `cargo metadata` is the only source for packages, library names, versions and the
  target directory. Nothing is derived from the package name except `<name>.xll`.
- `new` runs `cargo new` and then replaces the files, so cargo's rules for names,
  workspaces and git apply.
- `xllforge-build` emits `cargo:rustc-cdylib-link-arg=<file>.res`. MSVC `link.exe`
  converts the file itself with `cvtres.exe`, for both targets. The resource has
  language 0x0409 and code page 1200.
- The build script prints no `rerun-if-changed`, so cargo reruns it when any file of
  the package changes, including `Cargo.toml`.

## Descriptions and IntelliSense

User guide and file format: `docs/INTELLISENSE.md`. Code: `src/describe.rs`.

- The metadata comes from running `xlAutoOpen` in `xllforge-host`. Embedding it at compile
  time would allow reading any bitness on any system, but would miss `FunctionSpec`
  expressions and the diagnostics functions, whose texts exist only at run time. The
  descriptions must not differ from what Excel receives.
- The XLL is loaded in a child process: the tool starts itself with the hidden command
  `__registrations`. A crash is reported as an error, the XLL is not locked afterwards, and
  output of the add-in cannot mix with the result. The child prints the events of the mock
  host contract below.
- The add-in looks for `MdCallBack12` in the executable, so each program that uses
  `xllforge-host` exports it with `xllforge_host::export_callback()` in its build script. A
  library cannot do that for its users.
- One XLL describes both targets, see the user guide. `mock-test` checks for both that the
  descriptions equal the registrations.
- `build` deletes an old description file before it writes a new one, and the installer
  deletes the installed one if a new version has none. An old file would be wrong silently.
- Spaces at the end of a text are removed: `xlfRegister` gets two extra ones after the last
  description, because the Function Wizard cuts it off.

## Installer

User guide and behaviour: `docs/INSTALL.md`. Code: `crates/cargo-xllforge/templates` and
`src/installer.rs`.

- The logic exists once, in PowerShell, because users have no cargo. `cargo xllforge
  install` writes the scripts to `dist/` and runs them.
- Identity is the full installed path `%APPDATA%\<package>\<package>.xll`. An entry with
  any other path belongs to somebody else and keeps its content and order.
- Every check comes before the first change: Excel found, file present, bitness, mark of the
  web, Excel closed. Then files, then the registry.
- The mark of the web is only removed with `-Unblock`, and only from installed files.
- Uninstalling deletes files by name, never a folder with content.
- Scripts are rendered with CRLF; `.ps1` files start with a UTF-8 mark, `.cmd` files do not.

## Testing layers

1. `cargo test` on any OS: conversions, type-text derivation, layout asserts.
2. `cargo check --target x86_64-pc-windows-msvc` and
   `--target i686-pc-windows-msvc`: const layout asserts for both ABIs.
3. `xll-mock-host` (Windows, both bitnesses): loads the built `.xll`, exports
   `MdCallBack12`, drives `xlAutoOpen`, records `xlfRegister` calls, calls
   registered procedures, calls `xlAutoFree12` on `xlbitDLLFree` results,
   prints one JSON object per line.
4. Real Excel (Windows, COM automation from PowerShell):
   `tests/excel-e2e/run.ps1` registers the XLL, evaluates formulas, compares.

## mock-host CLI contract

```
xll-mock-host <path-to-xll> [--call NAME ARG... | --stress THREADS COUNT NAME ARG... | --wait | --cancel]... [--close]
```

- Output: JSON lines on stdout. `{"event":"open","result":1}`,
  `{"event":"register","procedure":"xf_add","type_text":"BBB$","function":"XF.ADD","args":"a,b","category":"xllforge","help":"Adds two numbers","arg_help":["First number","Second number  "]}`,
  `{"event":"call","function":"XF.ADD","result":{"num":5.0}}`,
  `{"event":"free","count":N}`, `{"event":"close","result":1}`.
- `--call` looks the function up by worksheet name, resolves the procedure
  with `GetProcAddress`, and dispatches by type text. Supported: up to 4
  arguments, each `B` (f64 by value), `Q` (XLOPER12 pointer), `U` (the same, but
  references stay references) or `K%` (FP12 pointer), and the return types `B`, `Q` and `K%`. As in Excel, a function with a `K%`
  argument is not called when a cell is text or an error, or when the argument is
  omitted; the result is `#VALUE!`.
- ARG syntax: a number -> Num; `"text"` or `s:text` -> Str; `true`/`false` ->
  Bool; `#N/A`, `#VALUE!`, `#NUM!`, `#DIV/0!` -> Err; `missing` -> Missing;
  `[1,2;3,4]` -> Multi (rows separated by `;`); `fill:1000x100:1.5` -> Multi with
  the same scalar in every cell; `ref:A3` or `ref:A1:A9` -> a reference. The n-th
  `--call` runs in cell `An` of `[Mock]Sheet1` and leaves its result there. The type text decides whether an array is passed
  as XLOPER12 or FP12.
- Asynchronous functions (`>` and one `X`, which counts as one of the 4 arguments): the
  `call` event has the result `{"pending":true}`, and the answer follows as
  `{"event":"async","function":"XF.SLOWADD","cell":"A1","result":{"num":5.0}}` at any time.
  `--wait` waits for all answers, for 60 s at most, and raises the event "ended". `--cancel`
  raises "canceled" and "ended"; answers of the calls before it are reported as `ignored`.
- `--stress` calls a thread-safe function from several threads, waits for the answers and reports only
  `{"event":"stress","function":"...","results":[{"count":1000,"result":{...}}]}`.
- Exit code 0 on success, 1 on failure with a JSON `{"event":"error",...}`
  line, 2 on wrong usage.
- Extra events: `register_event` (`procedure`, `number`), `cancel`, `unload` (`loaded` says whether the
  DLL is still in memory after `--close`), `unregister`, `unhandled` (`xlfn`), and `leaks` (`count`,
  `registered`). The `count` in `free` is a running total.
- The exe must export `MdCallBack12` undecorated on both targets.

## Conventions

- Stable Rust only, edition 2021. No nightly features.
- Zero third-party runtime dependencies in `xllforge-sys` and `xllforge`
  (`syn`/`quote`/`proc-macro2` allowed in `xllforge-macros` only).
- `#![deny(unsafe_op_in_unsafe_fn)]`; every `unsafe` block has a `// SAFETY:` comment.
- Output file names: `dist/win-x64/<name>.xll`, `dist/win-x86/<name>.xll`.
