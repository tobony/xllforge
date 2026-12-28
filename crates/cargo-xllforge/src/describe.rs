//! `cargo xllforge describe`: what an add-in registers with Excel, in several formats.
//!
//! The XLL is loaded in a child process with a fake Excel (`xllforge-host`), because only
//! running `xlAutoOpen` shows every function, however it was defined. A crash of the add-in
//! ends the child only, and the XLL is not locked afterwards. See docs/INTELLISENSE.md.

use std::path::Path;
use std::process::Command;

use xllforge_host::value::json_str;

use crate::json::Json;
use crate::{pe, read, Result, Target};

/// Hidden command that runs in the child process.
pub const CHILD: &str = "__registrations";

#[derive(Clone, Debug, PartialEq)]
pub struct Function {
    pub name: String,
    pub category: String,
    pub help: String,
    pub arguments: Vec<Argument>,
}

#[derive(Clone, Debug, PartialEq)]
pub struct Argument {
    /// As Excel shows it: optional arguments are in brackets.
    pub name: String,
    pub help: String,
}

#[derive(Clone, Copy, Debug, PartialEq)]
pub enum Format {
    Json,
    Markdown,
    IntelliSense,
}

impl Format {
    pub fn parse(name: &str) -> Result<Format> {
        match name {
            "json" => Ok(Format::Json),
            "markdown" => Ok(Format::Markdown),
            "intellisense" => Ok(Format::IntelliSense),
            _ => Err(format!(
                "unknown format {name:?}: use json, markdown or intellisense"
            )),
        }
    }

    /// `title` is the name of the add-in.
    pub fn render(self, title: &str, functions: &[Function]) -> String {
        match self {
            Format::Json => json(functions),
            Format::Markdown => markdown(title, functions),
            Format::IntelliSense => intellisense(functions),
        }
    }
}

/// Name of the file that Excel-DNA IntelliSense looks for next to `<name>.xll`.
pub fn intellisense_file(name: &str) -> String {
    format!("{name}.intellisense.xml")
}

/// The build this program can load: the one with its own bitness.
pub fn loadable() -> Option<Target> {
    if !cfg!(all(windows, target_env = "msvc")) {
        None
    } else if cfg!(target_arch = "x86_64") {
        Some(Target::X64)
    } else if cfg!(target_arch = "x86") {
        Some(Target::X86)
    } else {
        None
    }
}

/// The functions that the add-in registers when it is opened, in that order.
pub fn functions(xll: &Path) -> Result<Vec<Function>> {
    let native = loadable().ok_or(
        "reading the functions of an XLL needs Windows on x64 or x86, and a tool built for MSVC",
    )?;
    let target = pe::target(&read(xll)?).map_err(|e| format!("{}: {e}", xll.display()))?;
    if target != native {
        return Err(format!(
            "{} is for {}, but this program can only load {}; use that build of the add-in",
            xll.display(),
            target.dist_name(),
            native.dist_name()
        ));
    }
    let program = std::env::current_exe().map_err(|e| format!("cannot find this program: {e}"))?;
    let output = Command::new(program)
        .arg(CHILD)
        .arg(xll)
        .output()
        .map_err(|e| format!("cannot start this program again: {e}"))?;
    let events = String::from_utf8_lossy(&output.stdout);
    match (parse_events(&events), output.status.success()) {
        (Ok(functions), true) => Ok(functions),
        (Err(e), _) => Err(format!("{}: {e}", xll.display())),
        (Ok(_), false) => Err(format!(
            "{} ended the process that loaded it ({})\n{}",
            xll.display(),
            output.status,
            String::from_utf8_lossy(&output.stderr)
        )),
    }
}

/// Body of the [`CHILD`] command: loads the XLL and prints the events of the host.
pub fn child(xll: &str) -> Result {
    #[cfg(all(windows, target_env = "msvc"))]
    {
        use std::sync::{Arc, Mutex, PoisonError};
        let lines = Arc::new(Mutex::new(String::new()));
        let sink = lines.clone();
        let collected = move || lines.lock().unwrap_or_else(PoisonError::into_inner).clone();
        let sink = Box::new(move |line: &str| {
            let mut lines = sink.lock().unwrap_or_else(PoisonError::into_inner);
            *lines += "\n";
            *lines += line;
        });
        let add_in = xllforge_host::AddIn::load(xll, sink);
        let result = add_in.map(|add_in| {
            add_in.open();
            add_in.finish(false)
        });
        // Printed at once and on new lines, so that output of the add-in cannot get
        // into the middle of an event.
        println!("{}", collected());
        match result {
            Ok(true) => Ok(()),
            Ok(false) => Err("the add-in did not open".into()),
            Err(e) => {
                let message = json_str(&e);
                println!("\n{{\"event\":\"error\",\"message\":{message}}}");
                Err(e)
            }
        }
    }
    #[cfg(not(all(windows, target_env = "msvc")))]
    Err(format!("cannot load {xll} on this system"))
}

/// Reads the `register` events of the host. Any `error` event is an error.
pub fn parse_events(output: &str) -> Result<Vec<Function>> {
    let mut functions = Vec::new();
    // Other lines come from the add-in itself.
    for line in output.lines().filter(|l| l.starts_with("{\"event\":")) {
        let event = Json::parse(line)?;
        match event.str("event")? {
            "register" => functions.push(function(&event)?),
            "error" => return Err(event.str("message")?.into()),
            _ => {}
        }
    }
    Ok(functions)
}

fn function(event: &Json) -> Result<Function> {
    // Add-ins append spaces to the last text, because the Function Wizard cuts it off.
    let text = |s: &str| s.trim_end().to_string();
    let names = event.str("args")?;
    let names = names.split(',').filter(|_| !names.is_empty());
    let mut helps = event.array("arg_help")?.iter();
    let arguments = names.map(|name| Argument {
        name: name.trim().into(),
        help: helps
            .next()
            .and_then(Json::as_str)
            .map_or(String::new(), text),
    });
    Ok(Function {
        name: event.str("function")?.into(),
        category: text(event.str("category")?),
        help: text(event.str("help")?),
        arguments: arguments.collect(),
    })
}

fn json(functions: &[Function]) -> String {
    let list = |items: Vec<String>, indent: &str| match items.is_empty() {
        true => "[]".to_string(),
        false => format!(
            "[\n{indent}  {}\n{indent}]",
            items.join(&format!(",\n{indent}  "))
        ),
    };
    let argument = |a: &Argument| {
        format!(
            "{{ \"name\": {}, \"help\": {} }}",
            json_str(&a.name),
            json_str(&a.help)
        )
    };
    let function = |f: &Function| {
        format!(
            "{{\n      \"name\": {},\n      \"category\": {},\n      \"help\": {},\n      \"arguments\": {}\n    }}",
            json_str(&f.name),
            json_str(&f.category),
            json_str(&f.help),
            list(f.arguments.iter().map(argument).collect(), "      ")
        )
    };
    let functions = list(functions.iter().map(function).collect(), "  ");
    format!("{{\n  \"functions\": {functions}\n}}\n")
}

/// The format of docs/INTELLISENSE.md. The namespace has to match exactly.
fn intellisense(functions: &[Function]) -> String {
    let mut out = String::from(
        "<?xml version=\"1.0\" encoding=\"utf-8\"?>\n\
         <IntelliSense xmlns=\"http://schemas.excel-dna.net/intellisense/1.0\">\n  <FunctionInfo>\n",
    );
    let attributes =
        |name: &str, help: &str| format!("Name=\"{}\" Description=\"{}\"", xml(name), xml(help));
    for f in functions {
        out += &format!("    <Function {}", attributes(&f.name, &f.help));
        if f.arguments.is_empty() {
            out += " />\n";
            continue;
        }
        out += ">\n";
        for a in &f.arguments {
            out += &format!("      <Argument {} />\n", attributes(&a.name, &a.help));
        }
        out += "    </Function>\n";
    }
    out + "  </FunctionInfo>\n</IntelliSense>\n"
}

/// Text for an XML attribute.
fn xml(text: &str) -> String {
    let mut out = String::with_capacity(text.len());
    for c in text.chars() {
        match c {
            '&' => out += "&amp;",
            '<' => out += "&lt;",
            '>' => out += "&gt;",
            '"' => out += "&quot;",
            // Written literally, a parser turns these into spaces.
            '\t' | '\n' | '\r' => out += &format!("&#{};", u32::from(c)),
            // Not allowed in XML in any form; the reader would refuse the whole file.
            '\0'..='\u{1f}' | '\u{fffe}' | '\u{ffff}' => out.push('\u{fffd}'),
            c => out.push(c),
        }
    }
    out
}

/// A reference for the users of the add-in, grouped by category.
fn markdown(title: &str, functions: &[Function]) -> String {
    let mut out = format!("# {} functions\n", markdown_text(title));
    let mut categories: Vec<&str> = Vec::new();
    for f in functions {
        if !categories.contains(&f.category.as_str()) {
            categories.push(&f.category);
        }
    }
    for category in categories {
        let heading = match category {
            "" => "Other functions".into(),
            name => markdown_text(name),
        };
        out += &format!("\n## {heading}\n");
        for f in functions.iter().filter(|f| f.category == category) {
            out += &format!("\n### {}\n", markdown_text(&f.name));
            if !f.help.is_empty() {
                out += &format!("\n{}\n", markdown_text(&f.help));
            }
            let names: Vec<&str> = f.arguments.iter().map(|a| a.name.as_str()).collect();
            out += &format!("\n```text\n={}({})\n```\n", f.name, names.join(", "));
            if f.arguments.is_empty() {
                continue;
            }
            out += "\n| Argument | Description |\n|---|---|\n";
            for a in &f.arguments {
                // xllforge shows optional arguments as [name].
                let inner = a.name.strip_prefix('[').and_then(|n| n.strip_suffix(']'));
                let mut help = markdown_text(&a.help);
                if inner.is_some() {
                    help = format!("Optional. {help}").trim_end().into();
                }
                let name = markdown_text(inner.unwrap_or(&a.name));
                out += &format!("| {name} | {help} |\n");
            }
        }
    }
    out
}

/// Text that Markdown shows as it is, on one line.
fn markdown_text(text: &str) -> String {
    let mut out = String::with_capacity(text.len());
    for (i, line) in text.lines().enumerate() {
        out += if i > 0 { "<br>" } else { "" };
        for c in line.chars() {
            if "\\`*_[]<>|&~$".contains(c) || (out.is_empty() && "#+-=".contains(c)) {
                out.push('\\');
            }
            out.push(c);
        }
    }
    out
}

#[cfg(test)]
mod tests {
    use super::*;

    fn event(function: &str, args: &str, category: &str, help: &str, arg_help: &[&str]) -> String {
        let helps: Vec<String> = arg_help.iter().map(|h| json_str(h)).collect();
        format!(
            "{{\"event\":\"register\",\"procedure\":\"p\",\"type_text\":\"Q\",\"function\":{},\
             \"args\":{},\"category\":{},\"help\":{},\"arg_help\":[{}]}}",
            json_str(function),
            json_str(args),
            json_str(category),
            json_str(help),
            helps.join(",")
        )
    }

    fn sample() -> Vec<Function> {
        let events = [
            "noise of the add-in".to_string(),
            event(
                "A.ONE",
                "x,[y]",
                "Cat & Co",
                "a < b & \"c\"\r\n2nd | line",
                &["한글 'x'", "last  "],
            ),
            event("A.NOW", "", "", "", &[]),
            event("A.TWO", "x_1", "Cat & Co", "", &[]),
            "{\"event\":\"open\",\"result\":1}".to_string(),
        ];
        parse_events(&events.join("\r\n")).unwrap()
    }

    #[test]
    fn reads_events() {
        let functions = sample();
        assert_eq!(functions.len(), 3);
        let one = &functions[0];
        assert_eq!(
            (one.name.as_str(), one.category.as_str()),
            ("A.ONE", "Cat & Co")
        );
        let argument = |name: &str, help: &str| Argument {
            name: name.into(),
            help: help.into(),
        };
        // Without the spaces for the Function Wizard.
        assert_eq!(
            one.arguments,
            [argument("x", "한글 'x'"), argument("[y]", "last")]
        );
        assert_eq!(functions[1].arguments, []);
        assert_eq!(functions[2].arguments, [argument("x_1", "")]);

        let failed = "{\"event\":\"open\",\"result\":0}\n{\"event\":\"error\",\"message\":\"no\"}";
        assert_eq!(parse_events(failed), Err("no".into()));
    }

    #[test]
    fn intellisense_format() {
        // tests/intellisense-e2e reads the same file with the parser of Excel-DNA.
        let want = include_str!("../tests/data/escaping.intellisense.xml");
        let names: Vec<String> = (1..=40).map(|i| format!("a{i}")).collect();
        let helps: Vec<String> = (1..=40).map(|i| format!("help {i}")).collect();
        let helps: Vec<&str> = helps.iter().map(String::as_str).collect();
        let many = event(
            "A.MANY",
            &names.join(","),
            "",
            "tab\t, control \u{1}",
            &helps,
        );
        let mut functions = sample();
        functions.extend(parse_events(&many).unwrap());
        assert_eq!(Format::IntelliSense.render("x", &functions), want);
        assert_eq!(
            xml("a\u{1}b\u{0}\u{ffff}\t"),
            "a\u{fffd}b\u{fffd}\u{fffd}&#9;"
        );
    }

    #[test]
    fn many_arguments() {
        let names: Vec<String> = (1..=60).map(|i| format!("a{i}")).collect();
        let helps: Vec<String> = (1..=60).map(|i| format!("help {i}")).collect();
        let helps: Vec<&str> = helps.iter().map(String::as_str).collect();
        let functions = parse_events(&event("F", &names.join(","), "", "", &helps)).unwrap();
        assert_eq!(functions[0].arguments.len(), 60);
        let xml = Format::IntelliSense.render("x", &functions);
        assert_eq!(xml.matches("<Argument ").count(), 60);
        assert!(xml.contains("<Argument Name=\"a60\" Description=\"help 60\" />"));
        // Excel cuts the list of names at 255 characters; help without a name is not shown.
        let functions = parse_events(&event("F", "a,b", "", "", &["1", "2", "3"])).unwrap();
        assert_eq!(functions[0].arguments.len(), 2);
    }

    #[test]
    fn json_can_be_read_back() {
        let text = Format::Json.render("x", &sample());
        let json = Json::parse(&text).unwrap();
        let functions = json.array("functions").unwrap();
        assert_eq!(functions[0].str("help"), Ok("a < b & \"c\"\r\n2nd | line"));
        let arguments = functions[0].array("arguments").unwrap();
        assert_eq!(arguments[1].str("name"), Ok("[y]"));
        assert_eq!(functions[1].array("arguments"), Ok(&[][..]));
        assert_eq!(Format::Json.render("x", &[]), "{\n  \"functions\": []\n}\n");
    }

    #[test]
    fn markdown_format() {
        let want = r#"# my\_addin functions

## Cat \& Co

### A.ONE

a \< b \& "c"<br>2nd \| line

```text
=A.ONE(x, [y])
```

| Argument | Description |
|---|---|
| x | 한글 'x' |
| y | Optional. last |

### A.TWO

```text
=A.TWO(x_1)
```

| Argument | Description |
|---|---|
| x\_1 |  |

## Other functions

### A.NOW

```text
=A.NOW()
```
"#;
        assert_eq!(Format::Markdown.render("my_addin", &sample()), want);
        assert_eq!(markdown_text("# 1 - #2"), "\\# 1 - #2");
    }
}
