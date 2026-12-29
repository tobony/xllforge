# The `#[xl_fn]` macro

```rust
#![forbid(unsafe_code)]
use xllforge::xl_fn;

#[xl_fn(name = "XF.ADD", category = "Math", help = "Adds two numbers", thread_safe,
        args(a = "First number", b = "Second number"))]
fn add(a: f64, b: f64) -> f64 { a + b }

xllforge::addin! { name: "My add-in", functions: [add] }
```

## Options

All are optional. Texts are string literals of at most 255 UTF-16 units.

| Option | Meaning | Default |
|---|---|---|
| `name = "..."` | Worksheet name | Function name in upper case |
| `export = "..."` | Exported procedure name | See below |
| `category = "..."` | Function Wizard category | None |
| `help = "..."` | Function Wizard description | None |
| `thread_safe` | Excel may call the function from several threads (`$`) | Off |
| `volatile` | Recalculate the function whenever the sheet recalculates (`!`) | Off |
| `broadcast` | Apply the function to every cell of a range, see [below](#whole-ranges-in-one-call) | Off |
| `async` | Run the function on a thread of the add-in, see [ASYNC.md](ASYNC.md). Needs the feature `async` | Off |
| `args(param = "...")` | Descriptions of parameters | None |

- **Argument names** are the parameter names. `Option` parameters appear as `[name]`.
  Excel's limit of 255 characters applies to the whole list; the rest is cut off.
- **Default procedure name:** the worksheet name in lower case, with `.` replaced by
  `_`, non-ASCII characters by `u` and their hex code, and `xf_` in front unless it is
  there already. `XF.ADD` and `ADD` both give `xf_add`. The prefix keeps an export
  such as `log` from replacing a C library function.
- Procedure names must be unique in the add-in. Set `export` if two names collide.
- **Worksheet names** that are also cell references, such as `LOG10`, are rejected.
  Names of built-in functions, such as `SUM`, are not detected.

## Types

- **Parameters:** `f64`, `bool`, `i32`, `String`, `Option<T>`, `Vec<f64>`,
  `Vec<Vec<f64>>`, `XlMatrix`, `XlValue`, `XlArray`, `Result<T, XlError>`, or your own `FromXl` type.
- **Results:** the same types, `&'static str`, `XlError`, or your own `IntoXl` type.
  `Result<T, E>` works with `XlError`, `XlFailure`, `String`, and every `E` that converts into
  `XlFailure`; see [ERRORS.md](ERRORS.md).

| Signature | Type text | Panic shows |
|---|---|---|
| Only `f64` and `XlMatrix`, as parameters and result | `B` for each `f64`, `K%` for each `XlMatrix` | `#NUM!` (returned as NaN or null) |
| Anything else | All `Q` | `#VALUE!` |
| With `broadcast` | All `Q` | `#VALUE!` |
| With `async` | `>`, `Q` for each parameter, `X` | `#VALUE!` |

The choice affects more than speed. For `B` and `K%` arguments Excel itself converts the
input, including text such as `"3"`, and rejects errors before the call. For `Q` arguments
xllforge converts: text is not parsed as a number, and a range larger than one cell
passed to a scalar parameter gives `#VALUE!`. Changing a result from `f64` to
`Result<f64, XlError>` therefore also changes how the arguments are read.

`Result<f64, _>` costs almost nothing extra, even in many cells; texts and arrays do. See [PERF.md](PERF.md).

The macro recognises `f64`, `XlMatrix` and `xllforge::XlMatrix` by their spelling. An alias
works, but uses `Q`.

### `XlMatrix`

```rust
#[xl_fn(name = "XF.SCALE", thread_safe)]
fn scale(matrix: XlMatrix, k: f64) -> XlMatrix { matrix.map(|x| x * k) }   // K%K%B$
```

A dense block of numbers with 1 to 1,048,576 rows and 1 to 16,384 columns. It is the
[fastest way](PERF.md) to pass a large range. What users see:

| Cell in the range | `K%` (fast path) | `Q` (mixed with other types) |
|---|---|---|
| Empty | 0 | 0 |
| `TRUE` | 1 | 1 |
| Text `"5"` | 5 | `#VALUE!` |
| Other text | `#VALUE!` | `#VALUE!` |
| An error, such as `#N/A` | `#VALUE!` | that error |

One such cell makes the whole result an error. A NaN or infinity in a returned matrix
shows as `#NUM!` in that cell. To return another error, use
`Result<XlMatrix, XlError>`, which uses `Q`.

Each calculation thread keeps the memory of its last `K%` result until its next one.

### Whole ranges in one call

```rust
#[xl_fn(name = "XF.RATIO", thread_safe, broadcast)]
fn ratio(a: f64, b: f64) -> Result<f64, XlError> {
    if b == 0.0 { Err(XlError::Div0) } else { Ok(a / b) }
}
```

`=XF.RATIO(A1:B1000,C1:D1000)` calls `ratio` for each pair of cells and spills a range of
the same shape. `=XF.RATIO(A1:B1000,2)` uses 2 for every cell.

- Every parameter must be `f64`, and the result `f64` or `Result<f64, E>`, with
  the same error types as above.
- **Shapes:** single values and 1x1 ranges combine with every cell. All other ranges must
  have the same number of rows and columns, or the result is one `#VALUE!`. A row is
  not repeated down a table.
- **Errors stay in their cell.** Text gives `#VALUE!` there, an error value is passed on,
  and the function is not called for that cell. Empty cells are 0. An omitted argument
  gives `#VALUE!`.
- A panic for any cell makes the whole result one `#VALUE!`.
- The call runs on one thread. A function filled down is spread over all calculation
  threads, which can be faster when the function itself is slow; see [PERF.md](PERF.md).
- Excel versions without dynamic arrays need the formula entered with Ctrl+Shift+Enter.

## Generated code

For `add` above, next to the unchanged function:

```rust
xllforge::export_fn! {
    fn xf_add(a: f64, b: f64) -> f64 {
        const FUNCTION: Function = Function::new("XF.ADD");
        FUNCTION.number(|| Ok(add(a, b)))
    }
}
enum add {}
impl XlFunction for add { fn spec() -> FunctionSpec { /* names, "BBB$", help */ } }
```

`boundary::Function` handles errors and panics and writes them to the
[error log](ERRORS.md) under the worksheet name. A `Q` function converts its arguments and
calls the function inside `Function::value`. Functions that return `XlMatrix` on
the fast path use `Function::matrix`, and `broadcast` uses `Function::broadcast`. An `async`
function has no result; it converts its arguments and passes a closure to `Function::start`.

The enum has the same name as the function but is a type, so both can exist. `addin!`
finds the specification through the function's path: `functions: [add, math::scale]`.
No linker sections or start-up code are involved. Consequences:

- **A function missing from `addin!` is exported but not registered. There is no warning.**
- A type or module with the same name as the function cannot be in the same module.
- Use `#[xl_fn]` on free functions only, not inside `impl` blocks.
- The crate must be available under the name `xllforge`.

`addin!` takes more options after `functions`, in this order: `diagnostics: "PREFIX"` adds the functions
`PREFIX.LASTERROR` and `PREFIX.ERRORS`, exported as `xllforge_last_error` and
`xllforge_errors`, `error_log: N` sets the size of the log, see [ERRORS.md](ERRORS.md), and
`async_workers: N` and `async_queue: N` are described in [ASYNC.md](ASYNC.md#threads-and-queue).
`rtd: [SOURCE, ...]` lists the sources of [real-time data](RTD.md). It needs the feature `rtd` and may
have a `#[cfg(...)]` attribute.
An entry in `functions` can have a `#[cfg(...)]` attribute.

`addin!` still accepts a list of `FunctionSpec` expressions for functions exported by
hand. To mix both kinds, write macro functions as `<add as xllforge::XlFunction>::spec()`.

## `#![forbid(unsafe_code)]`

It works on stable Rust; no `deny` or `allow` is needed. The expansion contains
`#[unsafe(no_mangle)]` and `unsafe` blocks, but rustc does not report the
`unsafe_code` lint for code that comes from another crate's macro. For this to hold:

- The macro gives its `unsafe` tokens its own source location (`quote!`), never one
  from the user's code.
- The expansion must not contain `#[allow(unsafe_code)]`, which `forbid` rejects.

`unsafe` written in the user's function is still an error. Both directions are tested
with rustc 1.101. A change in how rustc treats this lint would break the build, not
the add-in's behaviour.

Calling a generated thunk that takes `Q` or `K%` arguments from a test needs `unsafe`. `examples/hello/tests/thunks.rs`
shows how to test the thunks of an add-in that forbids it. Read a result before you call the next thunk
on the same thread: single values and `K%` blocks are overwritten by the next one. Make arguments with
`boundary::value`, whose results stay valid until `xlAutoFree12`.

## Compile errors

These are reported at the offending code: generics, `self`, references (except a
`&'static str` result), `impl Trait`, `async fn`, `unsafe`, `extern`, parameter patterns,
a missing result, unknown options or parameters, invalid names, and types without
`FromXl` or `IntoXl`.

Type text is limited to 255 characters, so a function can have 254 parameters, and one
less for each of `thread_safe` and `volatile`. An `async` function can have 252. `K%` counts as two characters. Only the first 245 can have descriptions.

`crates/xllforge/tests/compile_fail.rs` checks messages and positions by running
`cargo check --offline` on a generated crate.
