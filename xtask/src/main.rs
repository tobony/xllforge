//! Commands for working on this repository. Run as `cargo xtask <command>`.
//! Everything an add-in project needs lives in crates/cargo-xllforge.

mod mock_test;

use std::path::Path;
use std::process::{Command, ExitCode};

use cargo_xllforge::{describe, read, write, Args, Context, Project, Result, Target, COMMANDS};

const MOCK_TEST: &str = "  mock-test [--release] [--target x64|x86|all]
      Run the hello add-in in xll-mock-host, with and without its optional
      features (Windows only)";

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
    // The configuration that users get is built last and stays in the target directory.
    let mut failed = 0;
    for with_features in [false, true] {
        failed += run_configuration(&project, &dll_name, targets, release, with_features)?;
    }
    match failed {
        0 => Ok(()),
        n => Err(format!("{n} mock-test check(s) failed")),
    }
}

/// Returns the number of failed checks.
fn run_configuration(
    project: &Project,
    dll_name: &str,
    targets: &[Target],
    release: bool,
    with_features: bool,
) -> Result<usize> {
    let options: &[&str] = match with_features {
        true => &[],
        false => &["--no-default-features"],
    };
    let mut failed = 0;
    // `build` describes all targets with the build that this program can load.
    let described = match describe::loadable() {
        None => None,
        Some(native) => {
            project.require_target(native)?;
            let dir = project.cargo_build(&[HELLO], options, native, release)?;
            Some(describe::functions(&dir.join(dll_name))?)
        }
    };
    for target in targets {
        project.require_target(*target)?;
        let dir = project.cargo_build(&[HELLO, "xll-mock-host"], options, *target, release)?;
        // Kept out of dist/ so that a debug build never replaces a release build.
        let xll = dir.join(format!("{HELLO}.xll"));
        write(&xll, &read(&dir.join(dll_name))?)?;
        let run = |arguments: &[&str]| {
            let output = Command::new(dir.join("xll-mock-host.exe"))
                .arg(&xll)
                .args(arguments)
                .output()
                .map_err(|e| format!("cannot run xll-mock-host: {e}"))?;
            let stdout = String::from_utf8_lossy(&output.stdout).into_owned();
            let exit = mock_test::Check {
                name: "exit status".into(),
                want: "exit code: 0".into(),
                got: output.status.to_string(),
            };
            let stderr = String::from_utf8_lossy(&output.stderr).into_owned();
            Ok::<_, String>((stdout, stderr, exit))
        };
        let (stdout, stderr, exit) = run(&mock_test::arguments())?;
        let mut checks = mock_test::check(&stdout, with_features);
        checks.push(exit);
        let mut all_output = format!("--- stdout\n{stdout}\n--- stderr\n{stderr}");
        for scenario in mock_test::SCENARIOS.iter().filter(|_| with_features) {
            let start = std::time::Instant::now();
            let (stdout, stderr, mut exit) = run(scenario.arguments)?;
            checks.push(scenario.check(&stdout, start.elapsed()));
            exit.name = format!("{}: exit status", scenario.name);
            checks.push(exit);
            all_output += &format!("--- {}\n{stdout}\n{stderr}", scenario.name);
        }

        if let Some(described) = &described {
            checks.push(mock_test::Check {
                name: "descriptions equal the registrations".into(),
                want: format!("{:?}", Ok::<_, String>(described)),
                got: format!("{:?}", describe::parse_events(&stdout)),
            });
        }

        let configuration = if with_features {
            "all features"
        } else {
            "no features"
        };
        println!("\nmock-test {} ({configuration})", target.triple());
        for check in &checks {
            let verdict = if check.passed() { "PASS" } else { "FAIL" };
            println!("  {verdict}  {}", check.name);
            if !check.passed() {
                println!("        want {}\n        got  {}", check.want, check.got);
            }
        }
        let failures = checks.iter().filter(|c| !c.passed()).count();
        if failures > 0 {
            println!("{all_output}");
        }
        failed += failures;
    }
    Ok(failed)
}
