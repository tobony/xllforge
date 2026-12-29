# xllforge

[![CI](https://github.com/tobony/xllforge/actions/workflows/ci.yml/badge.svg)](https://github.com/tobony/xllforge/actions/workflows/ci.yml)
[![OpenSSF Scorecard](https://api.scorecard.dev/projects/github.com/tobony/xllforge/badge)](https://scorecard.dev/viewer/?uri=github.com/tobony/xllforge)

Build native Excel XLL add-ins in Rust.

xllforge turns Rust functions into worksheet functions for 32-bit and 64-bit
desktop Excel on Windows. The result is a single `.xll` file with no .NET runtime
and nothing to register as administrator.

**Scope:** worksheet functions (UDFs), optionally asynchronous or with real-time data (RTD), MSVC
targets, stable Rust.
**Out of scope:** ribbon, task panes, object handles.

## Status

Early development; nothing is released yet.

| Part | State |
|---|---|
| Unit tests, layout checks for both targets | Pass in CI |
| Undecorated export names, x64 and x86 | Measured with MSVC `link.exe`, see [ABI notes](docs/ABI-NOTES.md) |
| Mock host tests, x64 and x86 | Pass in CI |
| Real Excel, 64-bit (Excel 2021) | Pass, 66 of 66 |
| Real Excel, 32-bit | Not tested yet; the x86 build is covered by the mock host only |
| `#[xl_fn]` macro | Done |
| Error messages, `LASTERROR` and `ERRORS` | Tested in 64-bit Excel; x86 with the mock host |
| Asynchronous functions (feature `async`) | Tested in 64-bit Excel; x86 with the mock host |
| Real-time data (feature `rtd`) | Tested in 64-bit Excel; x86 with a COM client in the unit tests |
| `cargo xllforge` tool, version information | Tested on Windows 11 for x64 and x86 |
| Installer in release zips | Tested with 64-bit Excel 2021, started normally |
| Argument help while typing | Tested in 64-bit Excel with Excel-DNA IntelliSense 1.9.0; not in 32-bit Excel |
| Packaging and signing | Work with a self-signed test certificate; no trusted certificate yet |
| GitHub release workflow | Written, not yet run |

## Quick start

You need Windows, [Rust](https://rustup.rs) and the Visual Studio C++ build tools
with the Windows SDK. `rust-toolchain.toml` selects the toolchain and both targets.

```powershell
cargo xtask build --release      # dist\win-x64 and dist\win-x86
cargo xtask mock-test            # tests without Excel
```

In Excel, choose File > Options > Add-ins > Excel Add-ins > Go > Browse and pick the
`.xll` that matches the bitness of Excel (File > Account > About Excel). Then try:

```text
=XF.ADD(2,3)        5
=XF.HELLO("Rust")   Hello, Rust!
=XF.SEQ(3)          1, 2, 3 in a column
=XF.SCALE(A1:C9,2)  every cell times 2
=XF.HEAD(150)       #NUM!, and =XF.LASTERROR() says why
=XF.SLOWADD(2,3,1000)   5 after a second, without blocking a calculation thread
=XF.TICK(1000)      counts up by itself, while you go on working
```

The add-in source is [examples/hello](examples/hello/src/lib.rs). Run
`cargo xtask help` for all commands.

## Use it in your own add-in

You need the same tools as above, but no checkout of this repository.

1. Install the build tool and create an add-in:

   ```powershell
   cargo install --git https://github.com/tobony/xllforge cargo-xllforge
   cargo xllforge new myaddin
   cd myaddin
   ```

2. Write plain Rust functions in `src/lib.rs`, mark each with `#[xl_fn]`, and
   list them in `addin!`. A function missing from that list is not registered.

   ```rust
   #![forbid(unsafe_code)]
   use xllforge::{xl_fn, XlError};

   #[xl_fn(name = "MY.AREA", category = "My functions", help = "Circle area", thread_safe)]
   fn area(radius: f64) -> f64 {
       std::f64::consts::PI * radius * radius
   }

   #[xl_fn(name = "MY.RATIO", category = "My functions", help = "a / b")]
   fn ratio(a: f64, b: f64) -> Result<f64, XlError> {
       if b == 0.0 { Err(XlError::Div0) } else { Ok(a / b) }
   }

   xllforge::addin! {
       name: "My add-in",
       functions: [area, ratio],
   }
   ```

3. Build:

   ```powershell
   rustup target add i686-pc-windows-msvc    # once, for 32-bit Excel
   cargo xllforge build --release
   ```

   This writes `dist\win-x64\myaddin.xll` for 64-bit Excel and
   `dist\win-x86\myaddin.xll` for 32-bit Excel. Add `--target x64` to build only
   the first.

4. Close Excel and run `cargo xllforge install`. Excel then loads the add-in at every
   start (`cargo xllforge uninstall` undoes this). Use the functions:

   ```text
   =MY.AREA(2)       12.56637
   =MY.RATIO(6,3)    2
   =MY.RATIO(1,0)    #DIV/0!
   ```

The name, version, authors and description in `Cargo.toml` appear in the file
properties of the `.xll`. `cargo xllforge package` makes zip files for distribution. Users extract one and
double-click `install.cmd`; see [docs/INSTALL.md](docs/INSTALL.md).
All commands and the version information are described in [docs/TOOL.md](docs/TOOL.md).

The build also writes `myaddin.intellisense.xml`. With the free add-in Excel-DNA IntelliSense,
users see your `help` and argument descriptions while they type; see
[docs/INTELLISENSE.md](docs/INTELLISENSE.md). `cargo xllforge describe --format markdown`
prints a function reference.

xllforge is pre-1.0. Add `rev = "<commit>"` to both xllforge dependencies in
`Cargo.toml` to pin a known-good commit.

**Without the tool:** an `.xll` is a renamed DLL. Any library crate with
`crate-type = ["cdylib"]` and the `xllforge` dependency works:

```powershell
cargo build --release --target x86_64-pc-windows-msvc
copy target\x86_64-pc-windows-msvc\release\myaddin.dll myaddin64.xll
```

Supported parameter and return types:

| Rust type | Excel side |
|---|---|
| `f64`, `i32`, `bool`, `String` | number, whole number, TRUE/FALSE, text |
| `Option<T>` (parameters) | optional argument; `None` when omitted or empty |
| `Vec<f64>`, `Vec<Vec<f64>>` | range or array of numbers; a returned `Vec<f64>` is a column |
| `XlMatrix` | range or array of numbers as one block; the fastest choice for large ranges |
| `XlValue` | any value, inspected by your code |
| `Result<T, XlError>` (returns) | the value, or an error such as `#DIV/0!`, `#NUM!`, `#N/A` |
| `Result<T, XlFailure>` (returns) | the same, with a message that says why |

Notes:

- Functions whose parameters and return are all `f64` or `XlMatrix` take a fast
  path where Excel coerces the arguments. In every other function xllforge converts the
  values and text is never parsed as a number, so `"3"` gives `#VALUE!`.
- `#[xl_fn(broadcast)]` on a function of `f64` lets it accept whole ranges:
  `=MY.RATIO(A1:A1000,B1:B1000)` is one call that spills 1000 results, with errors
  only in the cells concerned. See [docs/PERF.md](docs/PERF.md) for the gain.
- `Result<f64, _>` can be filled down almost as fast as `f64`, so return errors.
- A cell shows only `#NUM!`. To say why, return `XlFailure::new(XlError::Num, "...")` and add
  `diagnostics: "MY"` to `addin!`. Users then get `=MY.LASTERROR(B3)` and `=MY.ERRORS()`.
  See [docs/ERRORS.md](docs/ERRORS.md).
- `#[xl_fn(async)]` runs a function that waits, for example for a server, on a thread of the
  add-in. Excel calculates other cells meanwhile, and Esc works at once. Needs the feature
  `async`; see [docs/ASYNC.md](docs/ASYNC.md).
- Cells can show values that change by themselves, such as prices or measurements: publish
  them from any thread. Needs the feature `rtd`; see [docs/RTD.md](docs/RTD.md).
- Add `thread_safe` only to functions that touch no shared mutable state.
  Excel then calls them from several calculation threads.
- A panic never crosses into Excel. It surfaces as `#VALUE!` (or `#NUM!` on
  the fast path), and the message is in the error log.
- Excel blocks `.xll` files that carry the internet zone mark (downloaded or
  received by mail or chat). See [docs/INSTALL.md](docs/INSTALL.md#blocked-files).
- All `#[xl_fn]` options are in [docs/MACRO.md](docs/MACRO.md).

## Documentation

- [The `cargo xllforge` tool](docs/TOOL.md)
- [Installing an add-in](docs/INSTALL.md)
- [Argument help while typing](docs/INTELLISENSE.md)
- [Error details](docs/ERRORS.md)
- [Asynchronous functions](docs/ASYNC.md)
- [Real-time data](docs/RTD.md)
- [Design contract](docs/DESIGN.md)
- [Testing](docs/TESTING.md)
- [Performance](docs/PERF.md)
- [Packaging, signing and releasing](docs/RELEASING.md)
- [ABI notes](docs/ABI-NOTES.md)
- [Roadmap](docs/ROADMAP.md)
- [Security policy](SECURITY.md)

## License

Licensed under either of [Apache License 2.0](LICENSE-APACHE) or
[MIT License](LICENSE-MIT), at your option. See [NOTICE](NOTICE) for credits.

Microsoft and Excel are trademarks of the Microsoft group of companies. This project
is not affiliated with Microsoft.
