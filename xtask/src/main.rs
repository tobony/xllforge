//! Commands for working on this repository. Run as `cargo xtask <command>`.
//! Everything an add-in project needs lives in crates/cargo-xllforge.

mod mock_test;

use std::path::Path;
use std::process::{Command, ExitCode};

use cargo_xllforge::{describe, read, write, Args, Context, Project, Result, Target, COMMANDS};

const MOCK_TEST: &str = "  mock-test [--release] [--target x64|x86|all]
      Run the hello add-in in xll-mock-host (Windows only)";

const HELLO: &str = "xllforge-hello";

fn main() -> ExitCode {
    match run(std::env::args().skip(1).collect()) {
        Ok(()) => ExitCode::SUCCESS,
        Err(message) => {
            eprintln!("error: {message}");
            ExitCode::FAILURE
        }
    }
}

fn run(mut args: Vec<String>) -> Result {
    let usage = format!(
        "usage: cargo xtask <command>\n\n{MOCK_TEST}\n{COMMANDS}\n\n\
         The default package is {HELLO}, the default target is all."
    );
    if args.is_empty() {
        return Err(usage);
    }
    let manifest_dir = Path::new(env!("CARGO_MANIFEST_DIR"));
    let root = manifest_dir.parent().unwrap_or(manifest_dir);
    let command = args.remove(0);
    match command.as_str() {
        "mock-test" => {
            let mut args = Args(args);
            let (release, targets) = (args.flag("--release"), args.targets()?);
            args.finish()?;
            run_mock_tests(root, &targets, release)
        }
        "help" | "--help" | "-h" => {
            println!("{usage}");
            Ok(())
        }
        _ => {
            let context = Context {
                program: "cargo xtask",
                dir: root.into(),
                default_package: Some(HELLO),
            };
            cargo_xllforge::run(&context, &command, args)
                .unwrap_or_else(|| Err(format!("unknown command {command:?}\n\n{usage}")))
        }
    }
}

fn run_mock_tests(dir: &Path, targets: &[Target], release: bool) -> Result {
    if !cfg!(windows) {
        return Err("mock-test needs Windows: it runs xll-mock-host.exe".into());
    }
    let project = Project::load(dir)?;
    let dll_name = project.package(Some(HELLO), dir)?.dll_name()?;
    let mut failed = 0;
    // `build` describes all targets with the build that this program can load.
    let described = match describe::loadable() {
        None => None,
        Some(native) => {
            project.require_target(native)?;
            let dir = project.cargo_build(&[HELLO], native, release)?;
            Some(describe::functions(&dir.join(&dll_name))?)
        }
    };
    for target in targets {
        project.require_target(*target)?;
        let dir = project.cargo_build(&[HELLO, "xll-mock-host"], *target, release)?;
        // Kept out of dist/ so that a debug build never replaces a release build.
        let xll = dir.join(format!("{HELLO}.xll"));
        write(&xll, &read(&dir.join(&dll_name))?)?;
        let output = Command::new(dir.join("xll-mock-host.exe"))
            .arg(&xll)
            .args(mock_test::arguments())
            .output()
            .map_err(|e| format!("cannot run xll-mock-host: {e}"))?;
        let stdout = String::from_utf8_lossy(&output.stdout);
        let mut checks = mock_test::check(&stdout);
        checks.push(mock_test::Check {
            name: "exit status".into(),
            want: "exit code: 0".into(),
            got: output.status.to_string(),
        });

        if let Some(described) = &described {
            checks.push(mock_test::Check {
                name: "descriptions equal the registrations".into(),
                want: format!("{:?}", Ok::<_, String>(described)),
                got: format!("{:?}", describe::parse_events(&stdout)),
            });
        }

        println!("\nmock-test {}", target.triple());
        for check in &checks {
            let verdict = if check.passed() { "PASS" } else { "FAIL" };
            println!("  {verdict}  {}", check.name);
            if !check.passed() {
                println!("        want {}\n        got  {}", check.want, check.got);
            }
        }
        let failures = checks.iter().filter(|c| !c.passed()).count();
        if failures > 0 {
            println!("--- stdout\n{stdout}");
            println!("--- stderr\n{}", String::from_utf8_lossy(&output.stderr));
        }
        failed += failures;
    }
    match failed {
        0 => Ok(()),
        n => Err(format!("{n} mock-test check(s) failed")),
    }
}
