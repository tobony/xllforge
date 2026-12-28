//! Turns the annotated function into its export thunk and its `FunctionSpec`.

use proc_macro2::{Ident, Span, TokenStream};
use quote::{format_ident, quote};
use syn::ext::IdentExt;
use syn::spanned::Spanned;
use syn::{Error, FnArg, ItemFn, Pat, Result, ReturnType, Signature, Type};

use crate::options::{check_worksheet_name, default_procedure, procedure_ident, Options, MAX_TEXT};

/// `xlfRegister` takes 255 arguments, of which 10 come before the descriptions.
const MAX_DESCRIBED_ARGS: usize = 245;

struct Param {
    name: Ident,
    ty: Type,
}

pub fn expand(options: TokenStream, item: TokenStream) -> Result<TokenStream> {
    let options = Options::parse(options)?;
    let function: ItemFn = syn::parse2(item.clone()).map_err(|e| {
        Error::new(
            e.span(),
            format!("#[xl_fn] needs a function with a body: {e}"),
        )
    })?;
    let (params, ret) = signature(&function.sig)?;
    let name = &function.sig.ident;

    let (worksheet_name, name_span) = match &options.name {
        Some(name) => (name.value(), name.span()),
        None => (name.unraw().to_string().to_uppercase(), name.span()),
    };
    check_worksheet_name(&worksheet_name, name_span)?;
    let (procedure, procedure_span) = match &options.export {
        Some(export) => (procedure_ident(export)?, export.span()),
        None => {
            let procedure = default_procedure(&worksheet_name);
            (Ident::new(&procedure, Span::call_site()), name.span())
        }
    };
    if *name == procedure {
        return Err(Error::new(
            procedure_span,
            format!(
                "the exported procedure would also be called `{procedure}`; \
                 rename the function or set a different `export = \"...\"`"
            ),
        ));
    }

    let fast = is_fast(&params, &ret);
    let type_text = type_text(fast, params.len(), options.thread_safe);
    if type_text.len() > MAX_TEXT {
        let excess = type_text.len() - MAX_TEXT;
        return Err(Error::new(
            params[params.len() - excess].name.span(),
            format!(
                "too many parameters: Excel allows {} here",
                params.len() - excess
            ),
        ));
    }

    let arg_help = arg_help(&options, &params)?;
    let arg_names = arg_names(&params);
    let category = options.category.iter();
    let help = options.help.iter();
    let procedure_text = procedure.to_string();
    let thunk = thunk(name, &procedure, &params, &ret, fast);
    let vis = &function.vis;
    let cfg: Vec<_> = function
        .attrs
        .iter()
        .filter(|a| a.path().is_ident("cfg"))
        .collect();

    // The enum shares the function's name but lives in the type namespace, so
    // `addin!` reaches the specification through the function's path.
    Ok(quote! {
        #item

        ::xllforge::export_fn! {
            #(#cfg)*
            #[doc(hidden)]
            #[allow(non_snake_case)]
            #thunk
        }

        #(#cfg)*
        #[doc(hidden)]
        #[allow(non_camel_case_types, dead_code)]
        #vis enum #name {}

        #(#cfg)*
        impl ::xllforge::XlFunction for #name {
            fn spec() -> ::xllforge::FunctionSpec {
                ::xllforge::FunctionSpec::new(#procedure_text, #worksheet_name)
                    .type_text(#type_text)
                    .args(#arg_names)
                    #(.category(#category))*
                    #(.help(#help))*
                    #(.arg_help(#arg_help))*
            }
        }
    })
}

/// The exported function. Its signature must agree with [`type_text`].
fn thunk(name: &Ident, procedure: &Ident, params: &[Param], ret: &Type, fast: bool) -> TokenStream {
    // Own names, so that a parameter cannot shadow the function.
    let args: Vec<_> = (0..params.len())
        .map(|i| format_ident!("__xl_arg{i}"))
        .collect();
    if fast {
        return quote! {
            fn #procedure(#(#args: f64),*) -> f64 {
                ::xllforge::boundary::number(|| #name(#(#args),*))
            }
        };
    }
    let types = params.iter().map(|p| &p.ty);
    // Only a function that receives pointers is unsafe to call.
    let unsafety = (!params.is_empty()).then(|| {
        quote! {
            /// # Safety
            /// Called by Excel with valid arguments.
            unsafe
        }
    });
    quote! {
        #unsafety fn #procedure(#(#args: ::xllforge::LPXLOPER12),*) -> ::xllforge::LPXLOPER12 {
            ::xllforge::boundary::value::<#ret>(|| {
                #(
                    // SAFETY: Excel keeps its arguments valid during the call.
                    let #args = unsafe { ::xllforge::boundary::arg::<#types>(#args) }?;
                )*
                ::core::result::Result::Ok(#name(#(#args),*))
            })
        }
    }
}

/// Doubles are passed by value only when nothing else is involved.
fn is_fast(params: &[Param], ret: &Type) -> bool {
    is_path(ret, "f64") && params.iter().all(|p| is_path(&p.ty, "f64"))
}

fn type_text(fast: bool, params: usize, thread_safe: bool) -> String {
    let mut text = if fast { "B" } else { "Q" }.repeat(params + 1);
    if thread_safe {
        text.push('$');
    }
    text
}

/// Names for the Function Wizard; optional ones are shown in brackets.
fn arg_names(params: &[Param]) -> String {
    let names: Vec<_> = params
        .iter()
        .map(|p| {
            let name = p.name.unraw();
            match ungroup(&p.ty) {
                Type::Path(ty) if ty.path.segments.last().is_some_and(|s| s.ident == "Option") => {
                    format!("[{name}]")
                }
                _ => name.to_string(),
            }
        })
        .collect();
    names.join(",")
}

/// Descriptions by position, up to the last one that was given.
fn arg_help(options: &Options, params: &[Param]) -> Result<Vec<String>> {
    let mut help = Vec::new();
    for (name, text) in &options.args {
        let Some(index) = params.iter().position(|p| p.name.unraw() == name.unraw()) else {
            return Err(Error::new(
                name.span(),
                format!("the function has no parameter `{name}`"),
            ));
        };
        if index >= MAX_DESCRIBED_ARGS {
            return Err(Error::new(
                name.span(),
                format!("Excel allows descriptions for the first {MAX_DESCRIBED_ARGS} parameters"),
            ));
        }
        if help.len() <= index {
            help.resize(index + 1, String::new());
        }
        help[index] = text.value();
    }
    Ok(help)
}

/// Rejects signatures that cannot be called from Excel.
fn signature(sig: &Signature) -> Result<(Vec<Param>, Type)> {
    let error = |span, message: &str| Err(Error::new(span, message));
    if let Some(token) = &sig.asyncness {
        return error(token.span(), "worksheet functions cannot be async");
    }
    if let Some(token) = &sig.unsafety {
        return error(token.span(), "worksheet functions must be safe");
    }
    if let Some(abi) = &sig.abi {
        return error(
            abi.span(),
            "write a plain Rust function; #[xl_fn] generates the exported one",
        );
    }
    if !sig.generics.params.is_empty() {
        return error(
            sig.generics.span(),
            "worksheet functions cannot be generic or have lifetime parameters",
        );
    }
    if let Some(clause) = &sig.generics.where_clause {
        return error(clause.span(), "worksheet functions cannot be generic");
    }
    if let Some(variadic) = &sig.variadic {
        return error(variadic.span(), "worksheet functions cannot be variadic");
    }

    let mut params = Vec::new();
    for input in &sig.inputs {
        let input = match input {
            FnArg::Typed(input) => input,
            FnArg::Receiver(receiver) => {
                return error(
                    receiver.span(),
                    "worksheet functions cannot take `self`; use a free function",
                )
            }
        };
        let name = match &*input.pat {
            Pat::Ident(pat) if pat.by_ref.is_none() && pat.subpat.is_none() => pat.ident.clone(),
            other => {
                return error(
                    other.span(),
                    "parameters need a plain name, which Excel shows to the user",
                )
            }
        };
        check_type(&input.ty, "take")?;
        let ty = (*input.ty).clone();
        params.push(Param { name, ty });
    }

    let ReturnType::Type(_, ret) = &sig.output else {
        return error(sig.ident.span(), "worksheet functions must return a value");
    };
    if !is_static_str(ret) {
        check_type(ret, "return")?;
    }
    Ok((params, (**ret).clone()))
}

/// Catches types that never work. Others are checked by the compiler, through
/// the `FromXl` and `IntoXl` bounds in the thunk.
fn check_type(ty: &Type, verb: &str) -> Result<()> {
    let what = match ungroup(ty) {
        Type::Path(_) | Type::Macro(_) => return Ok(()),
        Type::Reference(_) => "references; use an owned type such as `String` or `Vec<Vec<f64>>`",
        Type::ImplTrait(_) => "`impl Trait`; name a concrete type",
        _ => "this type; see docs/MACRO.md for the supported ones",
    };
    Err(Error::new(
        ty.span(),
        format!("worksheet functions cannot {verb} {what}"),
    ))
}

fn is_static_str(ty: &Type) -> bool {
    matches!(ungroup(ty), Type::Reference(r)
        if r.mutability.is_none()
            && r.lifetime.as_ref().is_some_and(|l| l.ident == "static")
            && is_path(&r.elem, "str"))
}

fn is_path(ty: &Type, name: &str) -> bool {
    matches!(ungroup(ty), Type::Path(ty) if ty.qself.is_none() && ty.path.is_ident(name))
}

/// Removes parentheses and the invisible groups that `macro_rules!` adds.
fn ungroup(mut ty: &Type) -> &Type {
    loop {
        ty = match ty {
            Type::Group(group) => &group.elem,
            Type::Paren(paren) => &paren.elem,
            _ => return ty,
        };
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn parse(item: TokenStream) -> (Vec<Param>, Type) {
        signature(&syn::parse2::<ItemFn>(item).unwrap().sig).unwrap()
    }

    fn text_of(item: TokenStream) -> String {
        let (params, ret) = parse(item);
        type_text(is_fast(&params, &ret), params.len(), false)
    }

    fn error(options: TokenStream, item: TokenStream) -> String {
        expand(options, item).expect_err("an error").to_string()
    }

    /// Expansion without the whitespace that `TokenStream` prints.
    fn expanded(options: TokenStream, item: TokenStream) -> String {
        let tokens = expand(options, item).unwrap();
        tokens.to_string().replace(char::is_whitespace, "")
    }

    #[test]
    fn type_texts() {
        assert_eq!(
            text_of(quote!(
                fn f(a: f64, b: f64) -> f64 {
                    a
                }
            )),
            "BBB"
        );
        assert_eq!(
            text_of(quote!(
                fn f() -> f64 {
                    1.0
                }
            )),
            "B"
        );
        assert_eq!(
            text_of(quote!(
                fn f(a: (f64)) -> f64 {
                    a
                }
            )),
            "BB"
        );
        // One other type makes everything Q.
        assert_eq!(
            text_of(quote!(
                fn f(a: f64, b: i32) -> f64 {
                    a
                }
            )),
            "QQQ"
        );
        assert_eq!(
            text_of(quote!(
                fn f(a: f64) -> Result<f64, E> {
                    a
                }
            )),
            "QQ"
        );
        assert_eq!(
            text_of(quote!(
                fn f(a: Option<f64>) -> f64 {
                    a
                }
            )),
            "QQ"
        );
        assert_eq!(
            text_of(quote!(
                fn f() -> String {
                    a
                }
            )),
            "Q"
        );
        assert_eq!(
            text_of(quote!(
                fn f() -> &'static str {
                    ""
                }
            )),
            "Q"
        );
        assert_eq!(type_text(true, 2, true), "BBB$");
        assert_eq!(type_text(false, 0, true), "Q$");
    }

    #[test]
    fn thunk_signature_matches_type_text() {
        let fast = expanded(
            quote!(thread_safe),
            quote!(
                fn add(a: f64) -> f64 {
                    a
                }
            ),
        );
        assert!(fast.contains("fnxf_add(__xl_arg0:f64)->f64"), "{fast}");
        assert!(fast.contains(r#".type_text("BB$")"#), "{fast}");

        let slow = expanded(
            quote!(),
            quote!(
                fn neg(a: f64) -> bool {
                    a < 0.0
                }
            ),
        );
        let signature = "unsafefnxf_neg(__xl_arg0:::xllforge::LPXLOPER12)->::xllforge::LPXLOPER12";
        assert!(slow.contains(signature), "{slow}");
        assert!(slow.contains(r#".type_text("QQ")"#), "{slow}");
    }

    #[test]
    fn argument_names_and_descriptions() {
        let item = quote!(
            fn f(mut a: f64, r#type: i32, c: Option<f64>) -> f64 {
                a
            }
        );
        let (params, _) = parse(item);
        assert_eq!(arg_names(&params), "a,type,[c]");
        let help = |tokens| arg_help(&Options::parse(tokens).unwrap(), &params);
        assert!(help(quote!()).unwrap().is_empty());
        assert_eq!(help(quote!(args(type = "t"))).unwrap(), ["", "t"]);
        assert!(help(quote!(args(x = "t"))).is_err());
    }

    #[test]
    fn parameter_limit() {
        let item = |n: usize| {
            let params = (0..n).map(|i| format_ident!("p{i}"));
            quote!(fn many(#(#params: f64),*) -> f64 { 0.0 })
        };
        assert!(expand(quote!(), item(254)).is_ok());
        assert!(error(quote!(), item(255)).contains("Excel allows 254"));
        assert!(expand(quote!(thread_safe), item(253)).is_ok());
        assert!(error(quote!(thread_safe), item(260)).contains("Excel allows 253"));
        assert!(expand(quote!(args(p244 = "x")), item(250)).is_ok());
        assert!(error(quote!(args(p245 = "x")), item(250)).contains("first 245"));
    }

    #[test]
    fn name_clash_is_reported() {
        let item = quote!(
            fn xf_add(a: f64) -> f64 {
                a
            }
        );
        assert!(error(quote!(), item.clone()).contains("rename"));
        assert!(expand(quote!(export = "add_export"), item).is_ok());
    }

    #[test]
    fn cfg_applies_to_all_generated_items() {
        let text = expanded(
            quote!(),
            quote!(
                #[cfg(windows)]
                fn f() -> f64 {
                    1.0
                }
            ),
        );
        assert_eq!(text.matches("#[cfg(windows)]").count(), 4, "{text}");
    }
}
