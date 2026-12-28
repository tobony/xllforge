//! Command line: `<path-to-xll> [--call NAME ARG...]... [--close]`.

use xllforge_host::value::Value;

#[derive(Debug, PartialEq)]
pub struct Cli {
    pub xll: String,
    pub calls: Vec<(String, Vec<Value>)>,
    pub close: bool,
}

pub fn parse(args: impl IntoIterator<Item = String>) -> Result<Cli, String> {
    let mut args = args.into_iter().peekable();
    let xll = args
        .next()
        .filter(|a| !a.starts_with("--"))
        .ok_or("usage: xll-mock-host <path-to-xll> [--call NAME ARG...]... [--close]")?;
    let mut cli = Cli {
        xll,
        calls: Vec::new(),
        close: false,
    };
    while let Some(arg) = args.next() {
        match arg.as_str() {
            "--close" => cli.close = true,
            "--call" => {
                let name = args.next().ok_or("--call needs a function name")?;
                let mut values = Vec::new();
                while let Some(v) = args.next_if(|a| a != "--call" && a != "--close") {
                    values.push(Value::parse_arg(&v)?);
                }
                cli.calls.push((name, values));
            }
            other => return Err(format!("unexpected argument {other:?}")),
        }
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
            cli.calls,
            [
                ("F".into(), vec![Value::Num(1.0), Value::Str("x".into())]),
                ("G".into(), vec![])
            ]
        );
    }

    #[test]
    fn rejects_bad_usage() {
        for bad in [
            &[][..],
            &["--close"],
            &["a", "b"],
            &["a", "--call"],
            &["a", "--call", "F", "?"],
        ] {
            assert!(run(bad).is_err(), "{bad:?}");
        }
    }
}
