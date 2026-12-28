//! The `#[xl_fn]` attribute. Use it through the `xllforge` crate; docs/MACRO.md
//! describes the options and the generated code.

mod expand;
mod options;

use proc_macro::TokenStream;

/// Makes a safe Rust function callable from Excel.
///
/// ```ignore
/// #[xl_fn(name = "XF.ADD", category = "Math", help = "Adds two numbers",
///         thread_safe, args(a = "first number", b = "second number"))]
/// fn add(a: f64, b: f64) -> f64 { a + b }
/// ```
///
/// All options are optional. `export = "xf_add"` sets the name of the exported
/// procedure. `volatile` recalculates it whenever the sheet recalculates. `broadcast` lets a function of `f64` accept ranges and applies it to
/// every cell. `async` runs it on a thread of the add-in; this needs the feature `async` of
/// `xllforge`. List the function in `addin!` to register it.
#[proc_macro_attribute]
pub fn xl_fn(options: TokenStream, item: TokenStream) -> TokenStream {
    let item = proc_macro2::TokenStream::from(item);
    match expand::expand(options.into(), item.clone()) {
        Ok(tokens) => tokens.into(),
        Err(error) => {
            // Keep the function, so that other uses of it do not fail as well.
            let error = error.into_compile_error();
            quote::quote!(#item #error).into()
        }
    }
}
