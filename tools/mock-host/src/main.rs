//! A fake Excel host that loads an XLL and calls its functions without Excel.
//! The command line and the JSON output are specified in `docs/DESIGN.md`. The host
//! itself is the crate `xllforge-host`.

#![forbid(unsafe_code)]
// Elsewhere only the tests use the command line.
#![cfg_attr(not(windows), allow(dead_code))]

mod cli;

use std::process::ExitCode;

#[cfg(all(windows, not(target_env = "msvc")))]
compile_error!("xll-mock-host supports only the MSVC targets");

#[cfg(windows)]
fn main() -> ExitCode {
    let (code, message) = match cli::parse(std::env::args().skip(1)) {
        Ok(cli) => match run(&cli) {
            Ok(true) => return ExitCode::SUCCESS,
            Ok(false) => return ExitCode::from(1),
            Err(e) => (1, e),
        },
        Err(e) => (2, e),
    };
    println!(
        "{{\"event\":\"error\",\"message\":{}}}",
        xllforge_host::value::json_str(&message)
    );
    ExitCode::from(code)
}

#[cfg(windows)]
fn run(cli: &cli::Cli) -> Result<bool, String> {
    let add_in = xllforge_host::AddIn::load(&cli.xll, Box::new(|line| println!("{line}")))?;
    add_in.open();
    let limit = std::time::Duration::from_secs(60);
    for step in &cli.steps {
        match step {
            cli::Step::Call(name, args) => add_in.call(name, args),
            cli::Step::Stress {
                threads,
                count,
                name,
                args,
            } => add_in.stress(*threads, *count, name, args, limit),
            cli::Step::Wait => add_in.wait(limit),
            cli::Step::Cancel => add_in.cancel(),
        }
    }
    Ok(add_in.finish(cli.close))
}

#[cfg(not(windows))]
fn main() -> ExitCode {
    eprintln!("xll-mock-host only runs on Windows");
    ExitCode::from(2)
}
