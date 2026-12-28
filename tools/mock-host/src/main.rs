//! A fake Excel host that loads an XLL and calls its functions without Excel.
//! The command line and the JSON output are specified in `docs/DESIGN.md`.

#![deny(unsafe_op_in_unsafe_fn)]
// Elsewhere only the tests use the OS-independent modules.
#![cfg_attr(not(windows), allow(dead_code))]

mod abi;
mod cli;
mod dispatch;
mod host;
mod value;
#[cfg(windows)]
mod windows;

use std::process::ExitCode;

#[cfg(windows)]
fn main() -> ExitCode {
    let (code, message) = match cli::parse(std::env::args().skip(1)) {
        Ok(cli) => match windows::run(&cli) {
            Ok(true) => return ExitCode::SUCCESS,
            Ok(false) => return ExitCode::from(1),
            Err(e) => (1, e),
        },
        Err(e) => (2, e),
    };
    println!(
        "{{\"event\":\"error\",\"message\":{}}}",
        value::json_str(&message)
    );
    ExitCode::from(code)
}

#[cfg(not(windows))]
fn main() -> ExitCode {
    eprintln!("xll-mock-host only runs on Windows");
    ExitCode::from(2)
}
