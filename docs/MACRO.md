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
  `Vec<Vec<f64>>`, `XlValue`, `XlArray`, `Result<T, XlError>`, or your own `FromXl` type.
- **Results:** the same types, `&'static str`, `XlError`, or your own `IntoXl` type.

| Signature | Type text | Panic shows |
|---|---|---|
| Only `f64` parameters and an `f64` result | All `B` | `#NUM!` (returned as NaN) |
| Anything else | All `Q` | `#VALUE!` |

The choice affects more than speed. For `B` arguments Excel itself converts the input,
including text such as `"3"`, and rejects errors before the call. For `Q` arguments
xllforge converts: text is not parsed as a number, and a range larger than one cell
passed to a scalar parameter gives `#VALUE!`. Changing a result from `f64` to
`Result<f64, XlError>` therefore also changes how the arguments are read.

The macro recognises `f64` by its spelling. An alias of it works, but uses `Q`.

## Generated code

For `add` above, next to the unchanged function:

```rust
xllforge::export_fn! {
    fn xf_add(a: f64, b: f64) -> f64 { boundary::number(|| add(a, b)) }
}
enum add {}
impl XlFunction for add { fn spec() -> FunctionSpec { /* names, "BBB$", help */ } }
```

A `Q` function converts its arguments and calls the function inside
`boundary::value`, which handles errors and panics.

The enum has the same name as the function but is a type, so both can exist. `addin!`
finds the specification through the function's path: `functions: [add, math::scale]`.
No linker sections or start-up code are involved. Consequences:

- **A function missing from `addin!` is exported but not registered. There is no warning.**
- A type or module with the same name as the function cannot be in the same module.
- Use `#[xl_fn]` on free functions only, not inside `impl` blocks.
- The crate must be available under the name `xllforge`.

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

Calling a generated `Q` thunk from a test needs `unsafe`. `examples/hello/tests/thunks.rs`
shows how to test the thunks of an add-in that forbids it.

## Compile errors

These are reported at the offending code: generics, `self`, references (except a
`&'static str` result), `impl Trait`, `async`, `unsafe`, `extern`, parameter patterns,
a missing result, unknown options or parameters, invalid names, and types without
`FromXl` or `IntoXl`.

Type text is limited to 255 characters, so a function can have 254 parameters, or 253
with `thread_safe`. Only the first 245 can have descriptions.

`crates/xllforge/tests/compile_fail.rs` checks messages and positions by running
`cargo check --offline` on a generated crate.
