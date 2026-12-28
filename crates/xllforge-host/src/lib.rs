//! A fake Excel that loads an XLL and answers its callbacks, shared by `xll-mock-host`
//! and `cargo xllforge describe`. Not a stable API.
//!
//! Add-ins look for the callback `MdCallBack12` in the *executable* of the process. So a
//! program that uses [`AddIn`] needs this crate as a build dependency too, and a build
//! script that calls [`export_callback`].

#![deny(unsafe_op_in_unsafe_fn)]

pub mod abi;
pub mod dispatch;
pub mod host;
pub mod value;
#[cfg(all(windows, target_env = "msvc"))]
mod windows;

#[cfg(all(windows, target_env = "msvc"))]
pub use windows::AddIn;

/// For build scripts: exports `MdCallBack12` from the executables of the package under its
/// plain name. rustc does not export symbols from executables, so the linker is told.
///
/// Object-file symbol names produced by `#[no_mangle] extern "system"`:
/// - x86_64: `MdCallBack12` (no decoration).
/// - i686: `_MdCallBack12@16` (stdcall: leading underscore, 16 argument bytes,
///   that is int + int + pointer + pointer).
///
/// `/EXPORT:entryname=internalname` maps the plain name to the decorated symbol.
pub fn export_callback() {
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
