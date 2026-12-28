//! The one place that decides how functions are exported from the add-in.
//!
//! 32-bit stdcall symbols are decorated (`_xf_add@16`), but Excel must find the
//! plain name. The candidates and measurements are in docs/ABI-NOTES.md. To
//! switch mechanism, change [`export_fn!`] and [`exported_name`] together.

/// Defines `extern "system"` functions exported under their own, undecorated name.
///
/// ```
/// xllforge::export_fn! {
///     fn xf_twice(x: f64) -> f64 { xllforge::boundary::number(|| x * 2.0) }
/// }
/// ```
///
/// Functions that take pointers from Excel are written as `unsafe fn`.
#[macro_export]
macro_rules! export_fn {
    () => {};
    (
        $(#[$attr:meta])*
        fn $name:ident ( $($arg:ident : $ty:ty),* $(,)? ) $(-> $ret:ty)? $body:block
        $($rest:tt)*
    ) => {
        $(#[$attr])*
        #[unsafe(no_mangle)]
        pub extern "system" fn $name($($arg: $ty),*) $(-> $ret)? $body
        $crate::export_fn! { $($rest)* }
    };
    (
        $(#[$attr:meta])*
        unsafe fn $name:ident ( $($arg:ident : $ty:ty),* $(,)? ) $(-> $ret:ty)? $body:block
        $($rest:tt)*
    ) => {
        $(#[$attr])*
        #[unsafe(no_mangle)]
        pub unsafe extern "system" fn $name($($arg: $ty),*) $(-> $ret)? $body
        $crate::export_fn! { $($rest)* }
    };
}

/// The export-table name of a function defined with [`export_fn!`](crate::export_fn).
/// This is what gets registered with Excel.
pub const fn exported_name(procedure: &str) -> &str {
    procedure
}
