//! A small JSON reader for the output of `cargo metadata` and of the fake Excel.

/// Numbers, booleans and null are checked but not kept: nothing here needs them.
#[derive(Debug, PartialEq)]
pub enum Json {
    Scalar,
    String(String),
    Array(Vec<Json>),
    Object(Vec<(String, Json)>),
}

impl Json {
    pub fn parse(text: &str) -> Result<Json, String> {
        let mut parser = Parser { text, at: 0 };
        let value = parser.value(0)?;
        match parser.peek() {
            None => Ok(value),
            Some(_) => Err(parser.error("text after the value")),
        }
    }

    pub fn get(&self, key: &str) -> Option<&Json> {
        match self {
            Json::Object(members) => members.iter().find(|(k, _)| k == key).map(|(_, v)| v),
            _ => None,
        }
    }

    /// The string member `key`, or an error that names it.
    pub fn str(&self, key: &str) -> Result<&str, String> {
        self.get(key)
            .and_then(Json::as_str)
            .ok_or_else(|| format!("no string {key:?}"))
    }

    /// The array member `key`, or an error that names it.
    pub fn array(&self, key: &str) -> Result<&[Json], String> {
        match self.get(key) {
            Some(Json::Array(items)) => Ok(items),
            _ => Err(format!("no array {key:?}")),
        }
    }

    pub fn as_str(&self) -> Option<&str> {
        match self {
            Json::String(s) => Some(s),
            _ => None,
        }
    }
}

/// Deeper nesting is an error instead of a stack overflow.
const MAX_DEPTH: usize = 128;

struct Parser<'a> {
    text: &'a str,
    at: usize,
}

impl Parser<'_> {
    fn error(&self, what: &str) -> String {
        format!("invalid JSON at byte {}: {what}", self.at)
    }

    /// The next byte after white space, which is skipped.
    fn peek(&mut self) -> Option<u8> {
        let rest = &self.text[self.at..];
        self.at += rest.len() - rest.trim_start_matches([' ', '\t', '\r', '\n']).len();
        self.text.as_bytes().get(self.at).copied()
    }

    fn eat(&mut self, byte: u8) -> bool {
        let found = self.peek() == Some(byte);
        self.at += usize::from(found);
        found
    }

    fn expect(&mut self, byte: u8) -> Result<(), String> {
        match self.eat(byte) {
            true => Ok(()),
            false => Err(self.error(&format!("expected {:?}", char::from(byte)))),
        }
    }

    fn value(&mut self, depth: usize) -> Result<Json, String> {
        if depth > MAX_DEPTH {
            return Err(self.error("nested too deeply"));
        }
        match self.peek() {
            Some(b'"') => self.string().map(Json::String),
            Some(b'[') => {
                self.at += 1;
                let mut items = Vec::new();
                if self.eat(b']') {
                    return Ok(Json::Array(items));
                }
                loop {
                    items.push(self.value(depth + 1)?);
                    if !self.eat(b',') {
                        break;
                    }
                }
                self.expect(b']')?;
                Ok(Json::Array(items))
            }
            Some(b'{') => {
                self.at += 1;
                let mut members = Vec::new();
                if self.eat(b'}') {
                    return Ok(Json::Object(members));
                }
                loop {
                    let key = self.string()?;
                    self.expect(b':')?;
                    members.push((key, self.value(depth + 1)?));
                    if !self.eat(b',') {
                        break;
                    }
                }
                self.expect(b'}')?;
                Ok(Json::Object(members))
            }
            _ => {
                let rest = &self.text[self.at..];
                let is_end = |c: char| c.is_ascii_whitespace() || ",]}".contains(c);
                let word = &rest[..rest.find(is_end).unwrap_or(rest.len())];
                let number = word.starts_with(|c: char| c == '-' || c.is_ascii_digit())
                    && word.parse::<f64>().is_ok();
                if !number && !["true", "false", "null"].contains(&word) {
                    return Err(self.error("expected a value"));
                }
                self.at += word.len();
                Ok(Json::Scalar)
            }
        }
    }

    fn string(&mut self) -> Result<String, String> {
        self.expect(b'"')?;
        let mut out = String::new();
        loop {
            let rest = &self.text[self.at..];
            let Some(stop) = rest.find(['"', '\\']) else {
                return Err(self.error("unterminated string"));
            };
            out += &rest[..stop];
            self.at += stop + 1;
            if rest.as_bytes()[stop] == b'"' {
                return Ok(out);
            }
            let escape = self.text.as_bytes().get(self.at).copied();
            self.at += 1;
            out.push(match escape {
                Some(c @ (b'"' | b'\\' | b'/')) => char::from(c),
                Some(b'b') => '\u{8}',
                Some(b'f') => '\u{c}',
                Some(b'n') => '\n',
                Some(b'r') => '\r',
                Some(b't') => '\t',
                Some(b'u') => self.unicode_escape()?,
                _ => {
                    self.at -= 1;
                    return Err(self.error("unknown escape"));
                }
            });
        }
    }

    /// The character of a `\uXXXX` escape or surrogate pair, after the first `\u`.
    fn unicode_escape(&mut self) -> Result<char, String> {
        let mut units = vec![self.hex4()?];
        if (0xd800..0xdc00).contains(&units[0]) && self.text[self.at..].starts_with("\\u") {
            self.at += 2;
            units.push(self.hex4()?);
        }
        match char::decode_utf16(units).next() {
            Some(Ok(c)) => Ok(c),
            _ => Err(self.error("unpaired surrogate")),
        }
    }

    fn hex4(&mut self) -> Result<u16, String> {
        let digits = self.text.get(self.at..self.at + 4);
        let digits = digits.filter(|d| d.bytes().all(|b| b.is_ascii_hexdigit()));
        let unit = digits.and_then(|d| u16::from_str_radix(d, 16).ok());
        self.at += if unit.is_some() { 4 } else { 0 };
        unit.ok_or_else(|| self.error("expected four hexadecimal digits"))
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn reads_nested_values() {
        let json = Json::parse(r#" {"a": [1, -2.5e3, true, null, {}], "b": {"c": "d"}, "e": []} "#);
        let json = json.unwrap();
        assert_eq!(json.array("a").unwrap().len(), 5);
        assert_eq!(json.get("b").unwrap().str("c"), Ok("d"));
        assert_eq!(json.array("e"), Ok(&[][..]));
        assert!(json.str("a").unwrap_err().contains("\"a\""));
        assert!(json.array("b").is_err());
    }

    #[test]
    fn decodes_strings() {
        let text = r#""C:\\dir\\\"x\" \/\b\f\n\r\t \uD55c \ud83d\ude00 한""#;
        let want = "C:\\dir\\\"x\" /\u{8}\u{c}\n\r\t 한 😀 한";
        assert_eq!(Json::parse(text), Ok(Json::String(want.into())));
    }

    #[test]
    fn rejects_malformed_text() {
        let long = "[".repeat(100_000);
        for bad in [
            "",
            "{",
            "[1",
            "[1,]",
            "{\"a\"}",
            "{\"a\":}",
            "{a:1}",
            "\"a",
            "\"\\",
            "\"\\x\"",
            "\"\\u12",
            "\"\\u+123\"",
            "\"\\ud800\"",
            "\"\\ud800\\u0041\"",
            "tru",
            "nan",
            "1 2",
            &long,
        ] {
            assert!(Json::parse(bad).is_err(), "{:?}", &bad[..bad.len().min(20)]);
        }
        let good = r#"{"a":["\u00e9\\",1],"b":"한"}"#;
        for end in (0..good.len()).filter(|i| good.is_char_boundary(*i)) {
            assert!(Json::parse(&good[..end]).is_err());
        }
    }
}
