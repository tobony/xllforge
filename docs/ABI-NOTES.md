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

- Results are allocated by Rust and marked `xlbitDLLFree`; `xlAutoFree12` frees them.
- Results of calls *into* Excel are always passed to `xlFree` after a successful
  call. Excel does not mark them: `xlbitXLFree` is a bit the add-in sets when it
  returns Excel-allocated memory from a function. Based on SDK documentation;
  UNVERIFIED in Excel.

## Behaviour to confirm in Excel (UNVERIFIED)

- A function returning `B` cannot return an error value. A panic there returns NaN,
  expected to show as `#NUM!`. Functions returning `Q` show `#VALUE!`.
- `xlfUnregister` followed by `xlfSetName` with only the name removes the function.
- If the user cancels closing Excel after `xlAutoClose` ran, the functions may stay
  unregistered until the add-in is loaded again.
- The Function Wizard cuts off the end of the last argument description, so two
  spaces are appended to it.
