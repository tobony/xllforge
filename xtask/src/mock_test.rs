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
    ("XF.MSUM", &["[1,2;3,4]"], r#"{"num":10.0}"#),
    ("XF.MSUM", &["7"], r#"{"num":7.0}"#),
    ("XF.MSUM", &["[1,;3,4]"], r#"{"num":8.0}"#),
    ("XF.MSUM", &["[1,s:x]"], r##"{"err":"#VALUE!"}"##),
    ("XF.MSUM", &["fill:1000x100:0.5"], r#"{"num":50000.0}"#),
    ("XF.SCALE", &["[1,2;3,4]", "10"], r#"{"multi":{"rows":2,"cols":2,"values":[{"num":10.0},{"num":20.0},{"num":30.0},{"num":40.0}]}}"#),
    ("XF.SCALE", &["[1e308,1]", "1e10"], r##"{"multi":{"rows":1,"cols":2,"values":[{"err":"#NUM!"},{"num":10000000000.0}]}}"##),
    ("XF.RATIO", &["6", "3"], r#"{"num":2.0}"#),
    ("XF.RATIO", &["[1,2;3,s:x]", "[2,0;,1]"], r##"{"multi":{"rows":2,"cols":2,"values":[{"num":0.5},{"err":"#DIV/0!"},{"err":"#DIV/0!"},{"err":"#VALUE!"}]}}"##),
    ("XF.RATIO", &["[1,2]", "2"], r#"{"multi":{"rows":1,"cols":2,"values":[{"num":0.5},{"num":1.0}]}}"#),
    ("XF.RATIO", &["[1,2]", "[1;2]"], r##"{"err":"#VALUE!"}"##),
    ("XF.ADD", &["2", "3"], r#"{"num":5.0}"#),
    // The n-th call comes from cell An, so the messages are those of the calls above.
    ("XF.HEAD", &["10"], r#"{"num":1021.5550119995273}"#),
    ("XF.HEAD", &["150"], r##"{"err":"#NUM!"}"##),
    ("XF.LASTERROR", &[], r#"{"str":"XF.HEAD, [Mock]Sheet1!A23: pressure 150 MPa is outside 0..100"}"#),
    ("XF.LASTERROR", &["ref:A3"], r#"{"str":"XF.SAFEDIV, [Mock]Sheet1!A3: cannot divide 1 by 0"}"#),
    ("XF.LASTERROR", &["ref:A4"], r#"{"str":""}"#),
    ("XF.LASTERROR", &["ref:A1:A9"], r#"{"str":"XF.PANIC, [Mock]Sheet1!A9: panic: deliberate panic from XF.PANIC (<place>)"}"#),
    ("XF.LASTERROR", &["5"], r##"{"err":"#VALUE!"}"##),
    ("XF.RATIO", &["[1,2;3,s:x]", "[0,1;,1]"], r##"{"multi":{"rows":2,"cols":2,"values":[{"err":"#DIV/0!"},{"num":2.0},{"err":"#DIV/0!"},{"err":"#VALUE!"}]}}"##),
    ("XF.HELLO", &["#N/A"], r##"{"err":"#N/A"}"##),
    ("XF.ERRORS", &["2"], r##"{"multi":{"rows":2,"cols":5,"values":[{"str":"<time>"},{"str":"XF.RATIO"},{"str":"[Mock]Sheet1!A29"},{"str":"#DIV/0!"},{"str":"row 1, column 1: cannot divide 1 by 0 (2 other cells failed)"},{"str":"<time>"},{"str":"XF.HEAD"},{"str":"[Mock]Sheet1!A23"},{"str":"#NUM!"},{"str":"pressure 150 MPa is outside 0..100"}]}}"##),
    ("XF.ERRORS", &["0"], r##"{"err":"#NUM!"}"##),
];

/// One function for each way of passing values.
#[rustfmt::skip]
const REGISTRATIONS: &[(&str, &str)] = &[
    ("XF.ADD", r#"{"event":"register","procedure":"xf_add","type_text":"BBB$","function":"XF.ADD","args":"a,b","category":"xllforge","help":"Adds two numbers","arg_help":["First number","Second number  "]}"#),
    ("XF.SCALE", r#"{"event":"register","procedure":"xf_scale","type_text":"K%K%B$","function":"XF.SCALE","args":"matrix,k","category":"xllforge","help":"Multiplies every cell of a range by k","arg_help":[]}"#),
    ("XF.RATIO", r#"{"event":"register","procedure":"xf_ratio","type_text":"QQQ$","function":"XF.RATIO","args":"a,b","category":"xllforge","help":"Divides a by b, cell by cell when given ranges","arg_help":[]}"#),
    ("XF.LASTERROR", r#"{"event":"register","procedure":"xllforge_last_error","type_text":"QU!","function":"XF.LASTERROR","args":"[cell]","category":"xllforge hello","help":"Explains the latest error of this add-in, or the one in a cell","arg_help":["Cell or range with an error; if omitted, the latest error anywhere  "]}"#),
    ("XF.ERRORS", r#"{"event":"register","procedure":"xllforge_errors","type_text":"QQ!","function":"XF.ERRORS","args":"[count]","category":"xllforge hello","help":"Lists the latest errors of this add-in: time, function, cell, error, message","arg_help":["Number of rows, 20 if omitted  "]}"#),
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

/// Replaces times by `<time>` and source locations by `<place>`.
fn hide_variable(line: &str) -> String {
    let texts: Vec<String> = line
        .split('"')
        .map(|text| {
            let time = |(i, b): (usize, u8)| match i {
                4 | 7 => b == b'-',
                10 => b == b' ',
                13 | 16 => b == b':',
                19 => b == b'.',
                _ => b.is_ascii_digit(),
            };
            if text.len() == 23 && text.bytes().enumerate().all(time) {
                return "<time>".into();
            }
            match text.split_once("lib.rs:") {
                Some((before, position)) if position.ends_with(')') => {
                    let start = before.rfind('(').unwrap_or(before.len());
                    format!("{}(<place>)", &before[..start])
                }
                _ => text.to_string(),
            }
        })
        .collect();
    texts.join("\"")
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
    for (function, want) in REGISTRATIONS {
        let got = match lines.contains(want) {
            true => want.to_string(),
            false => find("register"),
        };
        add(&format!("register {function}"), want, got);
    }
    // Calls that failed inside the host leave an error event instead, so
    // results are matched by position among both kinds.
    let is_result = |l: &&&str| l.starts_with(&event("call")) || l.starts_with(&event("error"));
    let mut results = lines.iter().filter(is_result);
    for (function, args, result) in CASES {
        add(
            &format!("{function}({})", args.join(", ")),
            &format!(r#"{{"event":"call","function":"{function}","result":{result}}}"#),
            results
                .next()
                .map_or("(no output)".into(), |l| hide_variable(l)),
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
        let mut out = String::new();
        for (_, line) in REGISTRATIONS {
            out += &format!("{line}\r\n");
        }
        out += "{\"event\":\"open\",\"result\":1}\r\n";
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
    fn hides_what_differs_between_runs() {
        let line = r#"{"a":"2026-12-29 06:40:00.123","b":"panic: x (a\\src\\lib.rs:9:5)","c":"y"}"#;
        let want = r#"{"a":"<time>","b":"panic: x (<place>)","c":"y"}"#;
        assert_eq!(hide_variable(line), want);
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
