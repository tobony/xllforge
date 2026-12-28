//! The `cargo xllforge` command. See docs/TOOL.md.

use std::process::ExitCode;

fn main() -> ExitCode {
    match cargo_xllforge::main(std::env::args().skip(1).collect()) {
        Ok(()) => ExitCode::SUCCESS,
        Err(message) => {
            eprintln!("error: {message}");
            ExitCode::FAILURE
        }
    }
}
