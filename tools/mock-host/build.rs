//! Exports `MdCallBack12` from the executable under its plain name.
//!
//! Add-ins find the callback with
//! `GetProcAddress(GetModuleHandleW(NULL), "MdCallBack12")`, but rustc does not
//! export symbols from executables, so the linker has to be told.
//!
//! Object-file symbol names produced by `#[no_mangle] extern "system"`:
//! - x86_64: `MdCallBack12` (no decoration).
//! - i686: `_MdCallBack12@16` (stdcall: leading underscore, 16 argument bytes,
//!   that is int + int + pointer + pointer).
//!
//! `/EXPORT:entryname=internalname` maps the plain name to the decorated symbol.

fn main() {
    println!("cargo:rerun-if-changed=build.rs");
    let var = |name: &str| std::env::var(name).unwrap_or_default();
    if var("CARGO_CFG_TARGET_OS") != "windows" || var("CARGO_CFG_TARGET_ENV") != "msvc" {
        return;
    }
    let export = if var("CARGO_CFG_TARGET_ARCH") == "x86" {
        "/EXPORT:MdCallBack12=_MdCallBack12@16"
    } else {
        "/EXPORT:MdCallBack12"
    };
    println!("cargo:rustc-link-arg-bins={export}");
}
