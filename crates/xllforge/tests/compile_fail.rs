//! Compiles small invalid add-ins and checks which place each error points at.
//! Runs `cargo check` on one generated crate with a binary per case.
#![cfg(feature = "macros")]

use std::fs;
use std::path::Path;
use std::process::Command;

/// (case, source, expected `line:column`, expected message). Each source starts
/// on line 3, after `PRELUDE`.
const CASES: &[(&str, &str, &str, &str)] = &[
    (
        "generic",
        "#[xl_fn]\nfn f<T>(a: T) -> f64 { 0.0 }",
        "4:5",
        "cannot be generic",
    ),
    (
        "receiver",
        "#[xl_fn]\nfn f(&self) -> f64 { 0.0 }",
        "4:6",
        "cannot take `self`",
    ),
    (
        "reference",
        "#[xl_fn]\nfn f(a: &str) -> f64 { 0.0 }",
        "4:9",
        "cannot take references",
    ),
    (
        "returned_reference",
        "#[xl_fn]\nfn f(a: f64) -> &str { \"\" }",
        "4:17",
        "cannot return references",
    ),
    (
        "impl_trait",
        "#[xl_fn]\nfn f(a: impl Copy) -> f64 { 0.0 }",
        "4:9",
        "cannot take `impl Trait`",
    ),
    (
        "is_async",
        "#[xl_fn]\nasync fn f() -> f64 { 0.0 }",
        "4:1",
        "cannot be async",
    ),
    (
        "is_unsafe",
        "#[xl_fn]\nunsafe fn f() -> f64 { 0.0 }",
        "4:1",
        "must be safe",
    ),
    (
        "pattern",
        "#[xl_fn]\nfn f((a, b): (f64, f64)) -> f64 { 0.0 }",
        "4:6",
        "need a plain name",
    ),
    (
        "no_result",
        "#[xl_fn]\nfn f(a: f64) {}",
        "4:4",
        "must return a value",
    ),
    (
        "not_a_function",
        "#[xl_fn]\nstruct S;",
        "4:1",
        "needs a function",
    ),
    (
        "unknown_option",
        "#[xl_fn(nmae = \"X\")]\nfn f() -> f64 { 0.0 }",
        "3:9",
        "unknown option",
    ),
    (
        "unknown_argument",
        "#[xl_fn(args(b = \"X\"))]\nfn f(a: f64) -> f64 { a }",
        "3:14",
        "no parameter `b`",
    ),
    (
        "cell_name",
        "#[xl_fn]\nfn log10(a: f64) -> f64 { a }",
        "4:4",
        "cell reference",
    ),
    (
        "broadcast_parameter",
        "#[xl_fn(broadcast)]\nfn f(a: f64, b: i32) -> f64 { a }",
        "4:17",
        "every parameter must be `f64`",
    ),
    (
        "broadcast_result",
        "#[xl_fn(broadcast)]\nfn f(a: f64) -> bool { true }",
        "4:17",
        "the result must be `f64`",
    ),
    (
        "broadcast_nothing",
        "#[xl_fn(broadcast)]\nfn f() -> f64 { 0.0 }",
        "3:9",
        "at least one parameter",
    ),
    // The feature is off in the generated crate.
    (
        "async_without_feature",
        "#[xl_fn(async)]\nfn f() -> f64 { 0.0 }",
        "3:9",
        "need the feature `async`",
    ),
    (
        "async_options_without_feature",
        "#[xl_fn]\nfn f() -> f64 { 0.0 }\nxllforge::addin! { name: \"x\", functions: [f], async_workers: 2 }",
        "5:1",
        "need the feature `async`",
    ),
    (
        "token_without_async",
        "#[xl_fn]\nfn f(c: xllforge::CancelToken) -> f64 { 0.0 }",
        "4:9",
        "only functions with `#[xl_fn(async)]`",
    ),
    // Reported by the compiler through the trait bounds.
    (
        "argument_type",
        "#[xl_fn]\nfn f(a: u8) -> f64 { 0.0 }",
        "4:9",
        "`u8: FromXl`",
    ),
    (
        "result_type",
        "#[xl_fn]\nfn f(a: f64) -> u8 { 0 }",
        "4:17",
        "`u8: IntoXl`",
    ),
    (
        "error_type",
        "#[xl_fn]\nfn f() -> Result<f64, u8> { Ok(0.0) }",
        "4:11",
        "`XlFailure: From<u8>`",
    ),
    (
        "diagnostics_prefix",
        "#[xl_fn]\nfn f() -> f64 { 0.0 }\nxllforge::addin! { name: \"x\", functions: [f], diagnostics: \"1 A\" }",
        "5:1",
        "the diagnostics prefix must start with a letter",
    ),
    (
        "not_annotated",
        "fn f() -> f64 { 0.0 }\nxllforge::addin! { name: \"x\", functions: [f] }",
        "4:43",
        "`f`",
    ),
    // The macros must not weaken the lint for the user's own code.
    (
        "own_unsafe",
        "#[xl_fn]\nfn f() -> f64 { unsafe { 0.0 } }",
        "4:17",
        "usage of an `unsafe` block",
    ),
];

const PRELUDE: &str = "#![forbid(unsafe_code)]\nuse xllforge::xl_fn;\n";

#[test]
fn errors_point_at_the_cause() {
    let manifest_dir = Path::new(env!("CARGO_MANIFEST_DIR"));
    let root = Path::new(env!("CARGO_TARGET_TMPDIR")).join("compile_fail");
    let bin = root.join("src/bin");
    let _ = fs::remove_dir_all(&bin);
    fs::create_dir_all(&bin).unwrap();
    let manifest = format!(
        "[package]\nname = \"compile-fail\"\nedition = \"2021\"\n\
         [dependencies]\nxllforge = {{ path = {:?} }}\n[workspace]\n",
        manifest_dir
    );
    fs::write(root.join("Cargo.toml"), manifest).unwrap();
    // The same dependency versions as here, which are already downloaded.
    let lock = manifest_dir.join("../../Cargo.lock");
    if lock.exists() {
        fs::copy(lock, root.join("Cargo.lock")).unwrap();
    }
    for (name, source, ..) in CASES {
        let source = format!("{PRELUDE}{source}\nfn main() {{}}\n");
        fs::write(bin.join(format!("{name}.rs")), source).unwrap();
    }
    // A valid case shows that failures are not caused by the setup.
    let valid = "#[xl_fn]\nfn f(a: f64) -> f64 { a }\n\
                 xllforge::addin! { name: \"x\", functions: [f] }\nfn main() {}\n";
    fs::write(bin.join("valid.rs"), format!("{PRELUDE}{valid}")).unwrap();

    let output = Command::new(env!("CARGO"))
        .args(["check", "--offline", "--bins", "--keep-going"])
        .args(["--message-format", "short", "--color", "never"])
        .arg("--target-dir")
        .arg(root.join("target"))
        .current_dir(&root)
        .output()
        .unwrap();
    let output = String::from_utf8_lossy(&output.stderr);
    let errors_in = |name: &str| -> Vec<&str> {
        let file = format!("{name}.rs:");
        let after_file = |line| str::split_once(line, &file).map(|(_, rest)| rest);
        output
            .lines()
            .filter_map(after_file)
            .filter(|rest| rest.contains(": error"))
            .collect()
    };

    let mut problems = Vec::new();
    for (name, _, place, message) in CASES {
        let errors = errors_in(&format!("bin{}{name}", std::path::MAIN_SEPARATOR));
        let expected = |e: &&str| e.starts_with(&format!("{place}: ")) && e.contains(message);
        if !errors.iter().any(expected) {
            problems.push(format!(
                "{name}: expected {place} {message:?}, got {errors:#?}"
            ));
        }
    }
    assert!(problems.is_empty(), "{}\n\n{output}", problems.join("\n"));
    assert!(errors_in("valid").is_empty(), "{output}");
}
