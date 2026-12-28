//! `cargo xllforge new`: a small add-in that builds as it is.

use std::path::{Path, PathBuf};
use std::process::Command;

use crate::project::cargo;
use crate::{write, Result};

const REPOSITORY: &str = "https://github.com/tobony/xllforge";

/// Creates `dir/name`. `xllforge` is a local checkout to use instead of GitHub.
pub fn new(dir: &Path, name: &str, xllforge: Option<&Path>) -> Result<PathBuf> {
    check_name(name)?;
    let manifest = manifest(name, xllforge.map(|p| dir.join(p)).as_deref())?;
    // cargo refuses reserved names and existing directories, adds the package to
    // a surrounding workspace and creates a git repository where there is none.
    let status = Command::new(cargo())
        .current_dir(dir)
        .args(["new", "--quiet", "--lib", "--edition", "2021", name])
        .status()
        .map_err(|e| format!("cannot run cargo: {e}"))?;
    if !status.success() {
        return Err(format!("cargo new failed for {name}"));
    }
    let root = dir.join(name);
    for (file, content) in [
        ("Cargo.toml", manifest),
        ("build.rs", BUILD_RS.into()),
        ("src/lib.rs", lib_rs(name)),
        (".gitignore", "/target\n/dist\n".into()),
    ] {
        write(&root.join(file), content.as_bytes())?;
    }
    Ok(root)
}

fn check_name(name: &str) -> Result {
    let allowed = |c: char| c.is_ascii_alphanumeric() || c == '-' || c == '_';
    if !name.starts_with(|c: char| c.is_ascii_alphabetic()) || !name.chars().all(allowed) {
        return Err(format!(
            "invalid name {name:?}: use ASCII letters, digits, - and _, starting with a letter"
        ));
    }
    if [
        "xllforge",
        "xllforge-build",
        "xllforge-macros",
        "xllforge-sys",
    ]
    .contains(&name)
    {
        return Err(format!("the name {name} is taken by a dependency"));
    }
    Ok(())
}

/// Worksheet name of the sample function. Only the letters of the add-in name are
/// used: together with the dot they can never look like a cell reference.
pub fn sample_function(name: &str) -> String {
    let letters: String = name.chars().filter(char::is_ascii_alphabetic).collect();
    format!("{}.ADD", letters.to_ascii_uppercase())
}

fn manifest(name: &str, xllforge: Option<&Path>) -> Result<String> {
    let dependency = |krate: &str| match xllforge {
        None => Ok(format!("{krate} = {{ git = \"{REPOSITORY}\" }}")),
        Some(checkout) => {
            let path = std::path::absolute(checkout.join("crates").join(krate))
                .map_err(|e| format!("{}: {e}", checkout.display()))?;
            if !path.join("Cargo.toml").exists() {
                return Err(format!(
                    "{} is not an xllforge checkout: no crates/{krate}",
                    checkout.display()
                ));
            }
            let path = path.to_str().ok_or("the xllforge path is not Unicode")?;
            // Forward slashes work on Windows and need no escaping in TOML.
            let path = match cfg!(windows) {
                true => path.replace('\\', "/"),
                false => path.replace('\\', "\\\\").replace('"', "\\\""),
            };
            Ok(format!("{krate} = {{ path = \"{path}\" }}"))
        }
    };
    Ok(format!(
        r#"[package]
name = "{name}"
version = "0.1.0"
edition = "2021"
# Shown in the file properties of the .xll.
description = "{name} add-in for Excel"
# authors = ["Your name or company"]

[lib]
crate-type = ["cdylib"]

[dependencies]
{}

[build-dependencies]
{}
"#,
        dependency("xllforge")?,
        dependency("xllforge-build")?
    ))
}

const BUILD_RS: &str = "\
fn main() {
    // Name, version, authors and description come from Cargo.toml.
    xllforge_build::VersionInfo::new().embed();
}
";

fn lib_rs(name: &str) -> String {
    let function = sample_function(name);
    format!(
        r#"#![forbid(unsafe_code)]

use xllforge::xl_fn;

/// In a cell: `={function}(2,3)`
#[xl_fn(
    name = "{function}",
    category = "{name}",
    help = "Adds two numbers",
    thread_safe,
    args(a = "First number", b = "Second number")
)]
fn add(a: f64, b: f64) -> f64 {{
    a + b
}}

// Every function must be listed here, or Excel does not see it.
xllforge::addin! {{
    name: "{name}",
    functions: [add],
}}

#[cfg(test)]
mod tests {{
    #[test]
    fn adds() {{
        assert_eq!(super::add(2.0, 3.0), 5.0);
    }}
}}
"#
    )
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn names() {
        for good in ["demo", "my-addin", "A1_b"] {
            assert_eq!(check_name(good), Ok(()), "{good}");
        }
        for bad in ["", "1a", "-p", "a/b", "a b", "xllforge", "한글", "a\"b"] {
            assert!(check_name(bad).is_err(), "{bad}");
        }
        assert_eq!(sample_function("my-addin2"), "MYADDIN.ADD");
        assert_eq!(sample_function("a1"), "A.ADD");
    }

    #[test]
    fn dependencies() {
        let git = manifest("demo", None).unwrap();
        for krate in ["xllforge", "xllforge-build"] {
            let line = format!("\n{krate} = {{ git = \"{REPOSITORY}\" }}\n");
            assert!(git.contains(&line), "{git}");
        }
        let checkout = Path::new(env!("CARGO_MANIFEST_DIR")).join("../..");
        let local = manifest("demo", Some(&checkout)).unwrap();
        assert!(local.contains("crates/xllforge-build\" }"), "{local}");
        assert!(manifest("demo", Some(Path::new("nowhere"))).is_err());
    }
}
