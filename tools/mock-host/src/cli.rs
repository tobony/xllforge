//! Command line: `<path-to-xll> [step...] [--close]`; see [`USAGE`].

use xllforge_host::value::Value;

pub const USAGE: &str = "usage: xll-mock-host <path-to-xll> [--call NAME ARG... | --stress THREADS COUNT NAME ARG... | --wait | --cancel]... [--close]";

#[derive(Debug, PartialEq)]
pub struct Cli {
    pub xll: String,
    pub steps: Vec<Step>,
    pub close: bool,
}

#[derive(Debug, PartialEq)]
pub enum Step {
    Call(String, Vec<Value>),
    /// The same call, many times from several threads.
    Stress {
        threads: usize,
        count: usize,
        name: String,
        args: Vec<Value>,
    },
    /// Wait for the results of asynchronous calls.
    Wait,
    /// Interrupt the calculation.
    Cancel,
}

pub fn parse(args: impl IntoIterator<Item = String>) -> Result<Cli, String> {
    let mut args = args.into_iter().peekable();
    let xll = args.next().filter(|a| !a.starts_with("--")).ok_or(USAGE)?;
    let mut cli = Cli {
        xll,
        steps: Vec::new(),
        close: false,
    };
    while let Some(arg) = args.next() {
        let mut number = |what: &str| {
            let number = args.next().and_then(|n| n.parse().ok()).filter(|n| *n > 0);
            number.ok_or_else(|| format!("{arg} needs the number of {what}"))
        };
        let numbers = match arg.as_str() {
            "--close" => {
                cli.close = true;
                continue;
            }
            "--wait" => {
                cli.steps.push(Step::Wait);
                continue;
            }
            "--cancel" => {
                cli.steps.push(Step::Cancel);
                continue;
            }
            "--call" => None,
            "--stress" => Some((number("threads")?, number("calls")?)),
            other => return Err(format!("unexpected argument {other:?}")),
        };
        let name = args
            .next()
            .ok_or_else(|| format!("{arg} needs a function name"))?;
        let mut values = Vec::new();
        while let Some(v) = args.next_if(|a| !a.starts_with("--")) {
            values.push(Value::parse_arg(&v)?);
        }
        cli.steps.push(match numbers {
            None => Step::Call(name, values),
            Some((threads, count)) => Step::Stress {
                threads,
                count,
                name,
                args: values,
            },
        });
    }
    Ok(cli)
}

#[cfg(test)]
mod tests {
    use super::*;

    fn run(args: &[&str]) -> Result<Cli, String> {
        parse(args.iter().map(ToString::to_string))
    }

    #[test]
    fn parses_calls() {
        let cli = run(&["a.xll", "--call", "F", "1", "s:x", "--call", "G", "--close"]).unwrap();
        assert_eq!(cli.xll, "a.xll");
        assert!(cli.close);
        assert_eq!(
            cli.steps,
            [
                Step::Call("F".into(), vec![Value::Num(1.0), Value::Str("x".into())]),
                Step::Call("G".into(), vec![])
            ]
        );
    }

    #[test]
    fn parses_steps_of_asynchronous_tests() {
        let cli = run(&[
            "a.xll", "--stress", "8", "1000", "F", "1", "--cancel", "--wait",
        ])
        .unwrap();
        assert_eq!(
            cli.steps,
            [
                Step::Stress {
                    threads: 8,
                    count: 1000,
                    name: "F".into(),
                    args: vec![Value::Num(1.0)]
                },
                Step::Cancel,
                Step::Wait
            ]
        );
        assert!(!cli.close);
    }

    #[test]
    fn rejects_bad_usage() {
        for bad in [
            &[][..],
            &["--close"],
            &["a", "b"],
            &["a", "--call"],
            &["a", "--call", "F", "?"],
            &["a", "--stress", "0", "1", "F"],
            &["a", "--stress", "8", "F"],
            &["a", "--stress", "8", "10"],
            &["a", "--other"],
        ] {
            assert!(run(bad).is_err(), "{bad:?}");
        }
    }
}
