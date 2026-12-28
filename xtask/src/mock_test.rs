//! Runs the hello add-in in xll-mock-host and compares the JSON events.

/// (function, arguments, expected `result` JSON). XF.ADD runs again at the end to
/// show that the host survives XF.PANIC.
#[rustfmt::skip]
const CASES: &[(&str, &[&str], &str)] = &[
    ("XF.ADD", &["2", "3"], r#"{"num":5.0}"#),
    ("XF.HELLO", &["s:Rust"], r#"{"str":"Hello, Rust!"}"#),
    ("XF.SAFEDIV", &["1", "0"], r##"{"err":"#DIV/0!"}"##),
    ("XF.SAFEDIV", &["6", "3"], r#"{"num":2.0}"#),
    ("XF.SUM", &["[1,2;3,4]"], r#"{"num":10.0}"#),
    ("XF.SEQ", &["3"], r#"{"multi":{"rows":3,"cols":1,"values":[{"num":1.0},{"num":2.0},{"num":3.0}]}}"#),
    ("XF.DEFAULT", &["5"], r#"{"num":15.0}"#),
    ("XF.DEFAULT", &["5", "2"], r#"{"num":7.0}"#),
    ("XF.PANIC", &[], r##"{"err":"#VALUE!"}"##),
    ("XF.ADD", &["2", "3"], r#"{"num":5.0}"#),
];

/// Arguments for xll-mock-host after the XLL path.
pub fn arguments() -> Vec<&'static str> {
    let mut args = Vec::new();
    for (function, values, _) in CASES {
        args.extend(["--call", function]);
        args.extend(*values);
    }
    args.push("--close");
    args
}

pub struct Check {
    pub name: String,
    pub want: String,
    pub got: String,
}

impl Check {
    pub fn passed(&self) -> bool {
        self.want == self.got
    }
}

/// Compares the output of the mock host with the expectations. The host writes
/// one canonical form, so comparing the text compares the JSON.
pub fn check(output: &str) -> Vec<Check> {
    let lines: Vec<&str> = output.lines().map(str::trim).collect();
    let event = |name: &str| format!("{{\"event\":\"{name}\"");
    let find = |name: &str| {
        let line = lines.iter().find(|l| l.starts_with(&event(name)));
        line.map_or("(no such event)", |l| *l).to_string()
    };
    let mut checks = Vec::new();
    let mut add = |name: &str, want: &str, got: String| {
        checks.push(Check {
            name: name.into(),
            want: want.into(),
            got,
        });
    };

    add("open", r#"{"event":"open","result":1}"#, find("open"));
    // The registration order is up to the add-in.
    let want = r#"{"event":"register","procedure":"xf_add","type_text":"BBB$","function":"XF.ADD","args":"a,b"}"#;
    let got = match lines.contains(&want) {
        true => want.to_string(),
        false => find("register"),
    };
    add("register XF.ADD", want, got);
    // Calls that failed inside the host leave an error event instead, so
    // results are matched by position among both kinds.
    let is_result = |l: &&&str| l.starts_with(&event("call")) || l.starts_with(&event("error"));
    let mut results = lines.iter().filter(is_result);
    for (function, args, result) in CASES {
        add(
            &format!("{function}({})", args.join(", ")),
            &format!(r#"{{"event":"call","function":"{function}","result":{result}}}"#),
            results.next().map_or("(no output)", |l| *l).to_string(),
        );
    }
    let after_hello = lines
        .iter()
        .position(|l| l.contains(r#""function":"XF.HELLO","result""#))
        .and_then(|i| lines.get(i + 1))
        .is_some_and(|l| l.starts_with(&event("free")));
    add(
        "xlAutoFree12 after XF.HELLO",
        "true",
        after_hello.to_string(),
    );
    add("close", r#"{"event":"close","result":1}"#, find("close"));
    add(
        "no leaks",
        r#"{"event":"leaks","count":0,"registered":0}"#,
        find("leaks"),
    );
    for name in ["unhandled", "error"] {
        add(&format!("no {name} events"), "(no such event)", find(name));
    }
    checks
}

#[cfg(test)]
mod tests {
    use super::*;

    fn good_output() -> String {
        let mut out = String::from(
            "{\"event\":\"register\",\"procedure\":\"xf_add\",\"type_text\":\"BBB$\",\"function\":\"XF.ADD\",\"args\":\"a,b\"}\r\n{\"event\":\"open\",\"result\":1}\r\n",
        );
        for (function, _, result) in CASES {
            out += &format!(
                "{{\"event\":\"call\",\"function\":\"{function}\",\"result\":{result}}}\r\n"
            );
            if *function == "XF.HELLO" {
                out += "{\"event\":\"free\",\"count\":1}\r\n";
            }
        }
        out + "{\"event\":\"close\",\"result\":1}\r\n{\"event\":\"leaks\",\"count\":0,\"registered\":0}\r\n"
    }

    fn failures(output: &str) -> Vec<String> {
        let failed = check(output).into_iter().filter(|c| !c.passed());
        failed.map(|c| c.name).collect()
    }

    #[test]
    fn accepts_the_expected_output() {
        assert_eq!(failures(&good_output()), [""; 0]);
    }

    #[test]
    fn reports_differences() {
        let wrong = good_output().replace("Hello, Rust!", "Hello");
        assert_eq!(failures(&wrong), ["XF.HELLO(s:Rust)"]);
        let leaky = good_output().replace("\"count\":0", "\"count\":2");
        assert_eq!(failures(&leaky), ["no leaks"]);
        assert!(failures("").len() > CASES.len());
    }
}
