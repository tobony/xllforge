//! Parsing of `#[xl_fn(...)]` and the names derived from it.

use proc_macro2::{Ident, Span, TokenStream};
use syn::ext::IdentExt;
use syn::meta::ParseNestedMeta;
use syn::parse::Parser;
use syn::{Error, LitStr, Result};

/// Excel's limit for every registration string, in UTF-16 units.
pub const MAX_TEXT: usize = 255;

#[derive(Default)]
pub struct Options {
    pub name: Option<LitStr>,
    pub export: Option<LitStr>,
    pub category: Option<LitStr>,
    pub help: Option<LitStr>,
    pub thread_safe: bool,
    pub volatile: bool,
    /// Where `broadcast` was given.
    pub broadcast: Option<Span>,
    /// Where `async` was given.
    pub is_async: Option<Span>,
    pub args: Vec<(Ident, LitStr)>,
}

impl Options {
    pub fn parse(tokens: TokenStream) -> Result<Self> {
        let mut options = Self::default();
        let mut seen: Vec<Ident> = Vec::new();
        syn::meta::parser(|meta| {
            let Some(key) = meta.path.get_ident().cloned() else {
                return Err(meta.error("expected an option name"));
            };
            if seen.contains(&key) {
                return Err(meta.error(format!("`{key}` is given twice")));
            }
            match key.to_string().as_str() {
                "name" => options.name = Some(text(&meta)?),
                "export" => options.export = Some(text(&meta)?),
                "category" => options.category = Some(text(&meta)?),
                "help" => options.help = Some(text(&meta)?),
                "thread_safe" => options.thread_safe = true,
                "volatile" => options.volatile = true,
                "broadcast" => options.broadcast = Some(key.span()),
                "async" => options.is_async = Some(key.span()),
                "args" => meta.parse_nested_meta(|arg| {
                    let Some(name) = arg.path.get_ident().cloned() else {
                        return Err(arg.error("expected a parameter name"));
                    };
                    if options.args.iter().any(|(n, _)| n.unraw() == name.unraw()) {
                        return Err(arg.error(format!("`{name}` is described twice")));
                    }
                    options.args.push((name, text(&arg)?));
                    Ok(())
                })?,
                _ => {
                    return Err(meta.error(
                        "unknown option; expected `name`, `export`, `category`, `help`, \
                         `thread_safe`, `volatile`, `broadcast`, `async` or `args(...)`",
                    ))
                }
            }
            seen.push(key);
            Ok(())
        })
        .parse2(tokens)?;
        Ok(options)
    }
}

/// Parses `= "text"`.
fn text(meta: &ParseNestedMeta) -> Result<LitStr> {
    let literal: LitStr = meta.value()?.parse()?;
    let value = literal.value();
    if value.encode_utf16().count() > MAX_TEXT {
        return Err(Error::new(
            literal.span(),
            format!("Excel allows at most {MAX_TEXT} characters here"),
        ));
    }
    if value.contains('\0') {
        return Err(Error::new(literal.span(), "NUL characters are not allowed"));
    }
    Ok(literal)
}

/// Checks the rules for names that users can type in a formula.
pub fn check_worksheet_name(name: &str, span: Span) -> Result<()> {
    let valid_start = name.starts_with(|c: char| c.is_alphabetic() || c == '_');
    let valid = |c: char| c.is_alphanumeric() || c == '_' || c == '.';
    let message = if !valid_start || !name.chars().all(valid) {
        "must start with a letter or `_` and contain only letters, digits, `.` and `_`"
    } else if is_cell_reference(name) {
        "is also a cell reference; choose another with `name = \"...\"`"
    } else {
        return Ok(());
    };
    Err(Error::new(
        span,
        format!("worksheet name `{name}` {message}"),
    ))
}

/// Whether `name` is a cell between A1 and XFD1048576.
fn is_cell_reference(name: &str) -> bool {
    let digits = name.trim_start_matches(|c: char| c.is_ascii_alphabetic());
    let letters = &name[..name.len() - digits.len()];
    if !(1..=3).contains(&letters.len()) || !digits.bytes().all(|b| b.is_ascii_digit()) {
        return false;
    }
    let column = letters.bytes().fold(0, |n, b| {
        n * 26 + u32::from(b.to_ascii_uppercase() - b'A') + 1
    });
    column <= 16_384
        && digits
            .parse()
            .is_ok_and(|row| (1..=1_048_576).contains(&row))
}

/// Default procedure name: `XF.ADD` and `ADD` both become `xf_add`. The prefix
/// keeps exports such as `log` from replacing C library symbols.
pub fn default_procedure(worksheet_name: &str) -> String {
    let mut procedure = String::new();
    for c in worksheet_name.chars() {
        match c {
            _ if c.is_ascii_alphanumeric() => procedure.push(c.to_ascii_lowercase()),
            _ if c.is_ascii() => procedure.push('_'),
            // Exported names must be ASCII.
            _ => procedure.push_str(&format!("u{:x}", u32::from(c))),
        }
    }
    if procedure.starts_with("xf_") {
        procedure
    } else {
        format!("xf_{procedure}")
    }
}

/// Checks an explicit `export` name and turns it into an identifier.
pub fn procedure_ident(name: &LitStr) -> Result<Ident> {
    let text = name.value();
    let error = |message: &str| Err(Error::new(name.span(), message));
    if !text.is_ascii() || syn::parse_str::<Ident>(&text).is_err() {
        return error("the exported name must be an ASCII Rust identifier");
    }
    if text == "DllMain" || text.starts_with("xlAuto") || text.starts_with("xlAddInManagerInfo") {
        return error("this name is reserved for the add-in's entry points");
    }
    Ok(Ident::new(&text, Span::call_site()))
}

#[cfg(test)]
mod tests {
    use super::*;
    use quote::quote;

    fn error(tokens: TokenStream) -> String {
        Options::parse(tokens).err().expect("an error").to_string()
    }

    #[test]
    fn all_options() {
        let options = Options::parse(quote! {
            name = "XF.ADD", category = "Math", help = "Adds", thread_safe, volatile, broadcast,
            async, args(a = "first", type = "second"), export = "my_add",
        })
        .unwrap();
        assert_eq!(options.name.unwrap().value(), "XF.ADD");
        assert_eq!(options.category.unwrap().value(), "Math");
        assert_eq!(options.help.unwrap().value(), "Adds");
        assert_eq!(options.export.unwrap().value(), "my_add");
        assert!(options.thread_safe && options.volatile && options.broadcast.is_some());
        assert!(options.is_async.is_some());
        assert_eq!(options.args[1].0, "type");
        assert_eq!(options.args[1].1.value(), "second");

        let none = Options::parse(TokenStream::new()).unwrap();
        assert!(none.name.is_none() && !none.thread_safe && !none.volatile && none.args.is_empty());
        assert!(none.broadcast.is_none() && none.is_async.is_none());
    }

    #[test]
    fn invalid_options() {
        assert!(error(quote!(nmae = "X")).contains("unknown option"));
        assert!(error(quote!(name = "X", name = "Y")).contains("twice"));
        assert!(error(quote!(args(a = "1", a = "2"))).contains("twice"));
        assert!(error(quote!(name = 1)).contains("string literal"));
        assert!(!error(quote!(thread_safe = true)).is_empty());
        let long = "h".repeat(256);
        assert!(error(quote!(help = #long)).contains("255"));
    }

    #[test]
    fn worksheet_names() {
        let ok = |name| check_worksheet_name(name, Span::call_site()).is_ok();
        for name in [
            "XF.ADD",
            "ADD",
            "_X",
            "더하기",
            "XFE1",
            "LOG10.X",
            "A0",
            "ABCD1",
        ] {
            assert!(ok(name), "{name}");
        }
        for name in ["", "1A", "A B", "A-B", ".A", "A1", "log10", "XFD1048576"] {
            assert!(!ok(name), "{name}");
        }
    }

    #[test]
    fn procedure_names() {
        assert_eq!(default_procedure("XF.ADD"), "xf_add");
        assert_eq!(default_procedure("ADD"), "xf_add");
        assert_eq!(default_procedure("ACME.Price_2"), "xf_acme_price_2");
        assert_eq!(default_procedure("합"), "xf_ud569");
        let check = |name| procedure_ident(&LitStr::new(name, Span::call_site()));
        assert_eq!(check("my_add").unwrap(), "my_add");
        for name in ["", "a b", "fn", "합", "xlAutoOpen", "DllMain"] {
            assert!(check(name).is_err(), "{name}");
        }
    }
}
