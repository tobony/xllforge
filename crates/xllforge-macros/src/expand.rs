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
    expand_with(options, item, cfg!(feature = "async"))
}

fn expand_with(
    options: TokenStream,
    item: TokenStream,
    async_enabled: bool,
) -> Result<TokenStream> {
    let options = Options::parse(options)?;
    let function: ItemFn = syn::parse2(item.clone()).map_err(|e| {
        Error::new(
            e.span(),
            format!("#[xl_fn] needs a function with a body: {e}"),
        )
    })?;
    let (mut params, ret) = signature(&function.sig)?;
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

    let abi = match (options.is_async, options.broadcast) {
        (Some(span), _) if !async_enabled => {
            return Err(Error::new(
                span,
                "asynchronous functions need the feature `async` of the crate `xllforge`: \
                 xllforge = { ..., features = [\"async\"] }",
            ));
        }
        (Some(_), Some(span)) => {
            return Err(Error::new(span, "`broadcast` does not work with `async`"));
        }
        (Some(_), None) => Abi::Async {
            token: take_token(&mut params)?,
        },
        (None, broadcast) => {
            if let Some(token) = params.iter().find(|p| is_type(&p.ty, "CancelToken")) {
                return Err(Error::new(
                    token.ty.span(),
                    "only functions with `#[xl_fn(async)]` get a `CancelToken`",
                ));
            }
            match broadcast {
                Some(span) => {
                    check_broadcast(&params, &ret, span)?;
                    Abi::Broadcast
                }
                None => Abi::of(&params, &ret),
            }
        }
    };
    let type_text = type_text(&abi, params.len(), &options);
    check_type_text(&type_text, &params)?;

    let arg_help = arg_help(&options, &params)?;
    let arg_names = arg_names(&params);
    let category = options.category.iter();
    let help = options.help.iter();
    let procedure_text = procedure.to_string();
    let thunk = thunk(name, &worksheet_name, &procedure, &params, &ret, &abi);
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

/// How the exported function passes its values.
enum Abi {
    /// Numbers by value and matrices as blocks.
    Fast { params: Vec<Fast>, ret: Fast },
    /// Pointers to `XLOPER12`.
    Oper,
    /// Like `Oper`, applied to every cell.
    Broadcast,
    /// Arguments like `Oper`, then the handle. The result is delivered later.
    Async {
        /// Position of the `CancelToken` among the parameters of the function.
        token: Option<usize>,
    },
}

#[derive(Clone, Copy, PartialEq)]
enum Fast {
    Number,
    Matrix,
}

impl Fast {
    fn of(ty: &Type) -> Option<Self> {
        if is_path(ty, "f64") {
            Some(Self::Number)
        } else if is_type(ty, "XlMatrix") {
            Some(Self::Matrix)
        } else {
            None
        }
    }

    fn code(self) -> &'static str {
        match self {
            Self::Number => "B",
            Self::Matrix => "K%",
        }
    }
}

impl Abi {
    /// One type without a fast form makes everything `Q`.
    fn of(params: &[Param], ret: &Type) -> Self {
        let params: Option<Vec<_>> = params.iter().map(|p| Fast::of(&p.ty)).collect();
        match (params, Fast::of(ret)) {
            (Some(params), Some(ret)) => Self::Fast { params, ret },
            _ => Self::Oper,
        }
    }
}

/// The exported function. Its signature must agree with [`type_text`].
///
/// It always contains the worksheet name. That also keeps the linker from merging
/// functions with equal code: Excel would see one address, and use the type text that
/// was registered last for all of them.
fn thunk(
    name: &Ident,
    worksheet_name: &str,
    procedure: &Ident,
    params: &[Param],
    ret: &Type,
    abi: &Abi,
) -> TokenStream {
    // Own names, so that a parameter cannot shadow the function.
    let args: Vec<_> = (0..params.len())
        .map(|i| format_ident!("__xl_arg{i}"))
        .collect();
    let arg_names: Vec<_> = params.iter().map(|p| p.name.unraw().to_string()).collect();
    let unsafety = quote! {
        /// # Safety
        /// Called by Excel with valid arguments.
        unsafe
    };
    let function = quote! {
        const __XL_FUNCTION: ::xllforge::boundary::Function =
            ::xllforge::boundary::Function::new(#worksheet_name);
    };
    match abi {
        Abi::Fast { params, ret } => {
            let types = params.iter().map(|p| match p {
                Fast::Number => quote!(f64),
                Fast::Matrix => quote!(*const ::xllforge::FP12),
            });
            let matrices = || (0..params.len()).filter(|i| params[*i] == Fast::Matrix);
            let matrix = matrices().map(|i| &args[i]);
            let matrix_names = matrices().map(|i| &arg_names[i]);
            // Only a function that receives pointers is unsafe to call.
            let unsafety = matrices().next().map(|_| &unsafety);
            let (result, method) = match ret {
                Fast::Number => (quote!(f64), quote!(number)),
                Fast::Matrix => (quote!(*mut ::xllforge::FP12), quote!(matrix)),
            };
            quote! {
                #unsafety fn #procedure(#(#args: #types),*) -> #result {
                    #function
                    __XL_FUNCTION.#method(|| {
                        #(
                            // SAFETY: Excel keeps its arguments valid during the call.
                            let #matrix = unsafe { __XL_FUNCTION.matrix_arg(#matrix, #matrix_names) }?;
                        )*
                        ::core::result::Result::Ok(#name(#(#args),*))
                    })
                }
            }
        }
        Abi::Broadcast => {
            let call = quote!(#name(#(#args),*));
            let call = match Fast::of(ret) {
                Some(_) => quote!(::core::result::Result::<_, ::xllforge::XlError>::Ok(#call)),
                None => call,
            };
            quote! {
                #unsafety fn #procedure(#(#args: ::xllforge::LPXLOPER12),*) -> ::xllforge::LPXLOPER12 {
                    #function
                    // SAFETY: Excel keeps its arguments valid during the call.
                    unsafe {
                        __XL_FUNCTION.broadcast([#(#args),*], [#(#arg_names),*], |[#(#args),*]| #call)
                    }
                }
            }
        }
        Abi::Async { token } => {
            let types = params.iter().map(|p| &p.ty);
            // Without `mut` or a name of the user, so nothing can clash.
            let mut call: Vec<_> = args.iter().map(|arg| quote!(#arg)).collect();
            if let Some(token) = token {
                call.insert(*token, quote!(__xl_cancel));
            }
            quote! {
                #unsafety fn #procedure(
                    #(#args: ::xllforge::LPXLOPER12,)*
                    __xl_handle: ::xllforge::LPXLOPER12
                ) {
                    #function
                    let __xl_convert = || {
                        #(
                            // SAFETY: Excel keeps its arguments valid during the call.
                            let #args = unsafe { __XL_FUNCTION.arg::<#types>(#args, #arg_names) }?;
                        )*
                        ::core::result::Result::Ok(
                            move |__xl_cancel: ::xllforge::CancelToken| #name(#(#call),*)
                        )
                    };
                    // SAFETY: the handle is the argument of type `X`.
                    unsafe { __XL_FUNCTION.start::<#ret, _>(__xl_handle, __xl_convert) }
                }
            }
        }
        Abi::Oper => {
            let types = params.iter().map(|p| &p.ty);
            let unsafety = (!params.is_empty()).then_some(unsafety);
            quote! {
                #unsafety fn #procedure(#(#args: ::xllforge::LPXLOPER12),*) -> ::xllforge::LPXLOPER12 {
                    #function
                    __XL_FUNCTION.value::<#ret>(|| {
                        #(
                            // SAFETY: Excel keeps its arguments valid during the call.
                            let #args = unsafe { __XL_FUNCTION.arg::<#types>(#args, #arg_names) }?;
                        )*
                        ::core::result::Result::Ok(#name(#(#args),*))
                    })
                }
            }
        }
    }
}

/// Removes the `CancelToken`, which does not come from Excel, and returns its position.
fn take_token(params: &mut Vec<Param>) -> Result<Option<usize>> {
    let is_token = |p: &Param| is_type(&p.ty, "CancelToken");
    let Some(position) = params.iter().position(is_token) else {
        return Ok(None);
    };
    params.remove(position);
    match params.iter().find(|p| is_token(p)) {
        Some(second) => Err(Error::new(
            second.ty.span(),
            "a function can have only one `CancelToken`",
        )),
        None => Ok(Some(position)),
    }
}

/// `broadcast` works on numbers only.
fn check_broadcast(params: &[Param], ret: &Type, span: Span) -> Result<()> {
    if params.is_empty() {
        return Err(Error::new(span, "`broadcast` needs at least one parameter"));
    }
    if let Some(other) = params.iter().find(|p| !is_path(&p.ty, "f64")) {
        return Err(Error::new(
            other.ty.span(),
            "with `broadcast`, every parameter must be `f64`",
        ));
    }
    let is_result = matches!(ungroup(ret), Type::Path(ty)
        if ty.path.segments.last().is_some_and(|s| s.ident == "Result"));
    if is_path(ret, "f64") || is_result {
        return Ok(());
    }
    Err(Error::new(
        ret.span(),
        "with `broadcast`, the result must be `f64` or `Result<f64, XlError>`",
    ))
}

fn type_text(abi: &Abi, params: usize, options: &Options) -> String {
    let mut text = match abi {
        Abi::Fast { params, ret } => std::iter::once(ret)
            .chain(params)
            .map(|p| p.code())
            .collect(),
        Abi::Oper | Abi::Broadcast => "Q".repeat(params + 1),
        Abi::Async { .. } => format!(">{}X", "Q".repeat(params)),
    };
    // Reading the arguments and queueing the call is always thread-safe.
    if options.thread_safe || matches!(abi, Abi::Async { .. }) {
        text.push('$');
    }
    if options.volatile {
        text.push('!');
    }
    text
}

/// Reports the first parameter that does not fit.
fn check_type_text(text: &str, params: &[Param]) -> Result<()> {
    if text.len() <= MAX_TEXT {
        return Ok(());
    }
    // Drop codes from the end; only `K%` has two characters.
    let codes = text.trim_end_matches(['$', '!', 'X']);
    let mut excess = text.len() - MAX_TEXT;
    let mut fitting = params.len();
    for code in codes.split_inclusive(|c| c != 'K').rev() {
        if excess == 0 {
            break;
        }
        excess = excess.saturating_sub(code.len());
        fitting -= 1;
    }
    Err(Error::new(
        params[fitting].name.span(),
        format!("too many parameters: Excel allows {fitting} here"),
    ))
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
        return error(
            token.span(),
            "worksheet functions cannot be async; write an ordinary function that may block, \
             with `#[xl_fn(async)]`",
        );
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

/// A type of this crate, such as `XlMatrix`, alone or as `xllforge::XlMatrix`. If it is
/// another type of that name, the thunk does not compile.
fn is_type(ty: &Type, name: &str) -> bool {
    let Type::Path(ty) = ungroup(ty) else {
        return false;
    };
    let mut names = ty.path.segments.iter().rev().map(|s| &s.ident);
    ty.qself.is_none()
        && names.next().is_some_and(|last| last == name)
        && names.next().is_none_or(|krate| krate == "xllforge")
        && names.next().is_none()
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
        type_text(&Abi::of(&params, &ret), params.len(), &Options::default())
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
        let options = |tokens| Options::parse(tokens).unwrap();
        assert_eq!(
            type_text(&Abi::Oper, 0, &options(quote!(thread_safe))),
            "Q$"
        );
        let both = options(quote!(volatile, thread_safe));
        assert_eq!(type_text(&Abi::Oper, 1, &both), "QQ$!");
    }

    #[test]
    fn matrix_type_texts() {
        assert_eq!(
            text_of(quote!(
                fn f(a: XlMatrix, k: f64) -> xllforge::XlMatrix {
                    a
                }
            )),
            "K%K%B"
        );
        assert_eq!(
            text_of(quote!(
                fn f(a: ::xllforge::XlMatrix) -> f64 {
                    0.0
                }
            )),
            "BK%"
        );
        assert_eq!(
            text_of(quote!(
                fn f(a: other::XlMatrix) -> f64 {
                    0.0
                }
            )),
            "QQ"
        );
        assert_eq!(
            text_of(quote!(
                fn f(a: XlMatrix, b: String) -> f64 {
                    0.0
                }
            )),
            "QQQ"
        );
        assert_eq!(
            text_of(quote!(
                fn f(a: XlMatrix) -> Result<XlMatrix, XlError> {
                    a
                }
            )),
            "QQ"
        );
    }

    #[test]
    fn broadcast_thunk() {
        let item = quote!(
            fn f(a: f64, b: f64) -> f64 {
                a
            }
        );
        let text = expanded(quote!(broadcast, thread_safe), item);
        assert!(text.contains(r#".type_text("QQQ$")"#), "{text}");
        assert!(text.contains("Ok(f(__xl_arg0,__xl_arg1))"), "{text}");
        let item = quote!(
            fn f(a: f64) -> Result<f64, XlError> {
                Ok(a)
            }
        );
        let text = expanded(quote!(broadcast), item);
        assert!(text.contains("|[__xl_arg0]|f(__xl_arg0)"), "{text}");
    }

    #[test]
    fn async_thunk() {
        let expand = |options, item| {
            let tokens = expand_with(options, item, true)?;
            Ok::<_, Error>(tokens.to_string().replace(char::is_whitespace, ""))
        };
        let item = quote!(
            fn f(a: f64, cancel: xllforge::CancelToken, b: String) -> f64 {
                a
            }
        );
        let text = expand(quote!(async, volatile, args(b = "B")), item.clone()).unwrap();
        assert!(text.contains(r#".type_text(">QQX$!")"#), "{text}");
        assert!(text.contains(r#".args("a,b")"#), "{text}");
        assert!(
            text.contains("f(__xl_arg0,__xl_cancel,__xl_arg1)"),
            "{text}"
        );
        assert!(text.contains("arg::<String>(__xl_arg1,\"b\")"), "{text}");
        let nothing = quote!(
            fn f() -> f64 {
                1.0
            }
        );
        let text = expand(quote!(async, thread_safe), nothing.clone()).unwrap();
        assert!(text.contains(r#".type_text(">X$")"#), "{text}");

        let error = |options, item| expand(options, item).unwrap_err().to_string();
        assert!(error(quote!(async, broadcast), item.clone()).contains("does not work"));
        assert!(error(quote!(), item).contains("only functions with"));
        let twice = quote!(
            fn f(a: CancelToken, b: CancelToken) -> f64 {
                1.0
            }
        );
        assert!(error(quote!(async), twice).contains("only one"));
        let off = expand_with(quote!(async), nothing, false).unwrap_err();
        assert!(off.to_string().contains("feature `async`"));

        let many = |n: usize| {
            let params = (0..n).map(|i| format_ident!("p{i}"));
            quote!(fn many(#(#params: f64),*) -> f64 { 0.0 })
        };
        assert!(expand(quote!(async), many(252)).is_ok());
        assert!(error(quote!(async), many(253)).contains("Excel allows 252"));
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
        let matrices = |n: usize| {
            let params = (0..n).map(|i| format_ident!("p{i}"));
            quote!(fn many(#(#params: XlMatrix),*) -> f64 { 0.0 })
        };
        assert!(expand(quote!(), matrices(127)).is_ok());
        assert!(error(quote!(), matrices(130)).contains("Excel allows 127"));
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
