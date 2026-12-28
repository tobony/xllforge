//! Owned values, their XLOPER12 form, their JSON form and the ARG syntax.

use crate::abi::*;
use std::fmt::Write;

#[derive(Clone, Debug, PartialEq)]
pub enum Value {
    Num(f64),
    Str(String),
    Bool(bool),
    Err(i32),
    Missing,
    Nil,
    /// Cells of the only sheet.
    Ref(Area),
    /// A sheet without cells, as `xlSheetId` returns it.
    Sheet(usize),
    Multi {
        rows: usize,
        cols: usize,
        values: Vec<Value>,
    },
}

/// Quotes and escapes `s` as a JSON string.
pub fn json_str(s: &str) -> String {
    let mut out = String::with_capacity(s.len() + 2);
    out.push('"');
    for c in s.chars() {
        match c {
            '"' => out.push_str("\\\""),
            '\\' => out.push_str("\\\\"),
            '\n' => out.push_str("\\n"),
            '\r' => out.push_str("\\r"),
            '\t' => out.push_str("\\t"),
            c if (c as u32) < 0x20 => {
                let _ = write!(out, "\\u{:04x}", c as u32);
            }
            c => out.push(c),
        }
    }
    out.push('"');
    out
}

impl Value {
    /// Reads the handle that an add-in gives back.
    ///
    /// # Safety
    /// `p` must be null or point to an initialised XLOPER12.
    pub unsafe fn read_handle(p: *const Xloper12) -> Option<usize> {
        if p.is_null() {
            return None;
        }
        // SAFETY: readable per this function's contract; see `read` for the alignment.
        let op = unsafe { p.read_unaligned() };
        if op.xltype != XLTYPE_BIGDATA {
            return None;
        }
        // SAFETY: `xltype` says that this member is active.
        Some(unsafe { op.val.bigdata }.handle)
    }

    pub fn to_json(&self) -> String {
        match self {
            // JSON has no NaN or infinity, and Excel shows them as #NUM! anyway.
            Value::Num(n) if !n.is_finite() => Value::Err(ERR_NUM).to_json(),
            Value::Num(n) => format!("{{\"num\":{n:?}}}"),
            Value::Str(s) => format!("{{\"str\":{}}}", json_str(s)),
            Value::Bool(b) => format!("{{\"bool\":{b}}}"),
            Value::Err(e) => match error_text(*e) {
                Some(t) => format!("{{\"err\":\"{t}\"}}"),
                None => format!("{{\"err\":\"unknown error code {e}\"}}"),
            },
            Value::Missing => "{\"missing\":true}".into(),
            Value::Nil => "{\"nil\":true}".into(),
            Value::Ref(a) => format!(
                "{{\"ref\":[{},{},{},{}]}}",
                a.first_row, a.last_row, a.first_column, a.last_column
            ),
            Value::Sheet(id) => format!("{{\"sheet\":{id}}}"),
            Value::Multi { rows, cols, values } => {
                let cells: Vec<String> = values.iter().map(Value::to_json).collect();
                format!(
                    "{{\"multi\":{{\"rows\":{rows},\"cols\":{cols},\"values\":[{}]}}}}",
                    cells.join(",")
                )
            }
        }
    }

    /// Reads a value an add-in handed to the host. The ownership bits are ignored.
    ///
    /// # Safety
    /// `p` must be null or point to an initialised XLOPER12 (of any alignment)
    /// whose string or array payload is valid for reads.
    pub unsafe fn read(p: *const Xloper12) -> Result<Value, String> {
        if p.is_null() {
            return Err("null XLOPER12 pointer".into());
        }
        // SAFETY: the caller guarantees an initialised XLOPER12. 32-bit code may
        // place one on the stack with 4-byte alignment only.
        let op = unsafe { p.read_unaligned() };
        // SAFETY (each union read below): `xltype` names the active member, and
        // every bit pattern is valid for the plain integer/float/pointer members.
        Ok(match op.xltype & XLTYPE_MASK {
            XLTYPE_NUM => Value::Num(unsafe { op.val.num }),
            // SAFETY: as above.
            XLTYPE_INT => Value::Num(f64::from(unsafe { op.val.w })),
            // SAFETY: as above.
            XLTYPE_BOOL => Value::Bool(unsafe { op.val.xbool } != 0),
            // SAFETY: as above.
            XLTYPE_ERR => Value::Err(unsafe { op.val.err }),
            XLTYPE_MISSING => Value::Missing,
            XLTYPE_NIL => Value::Nil,
            // SAFETY: as above.
            XLTYPE_SREF => Value::Ref(unsafe { op.val.sref }.area),
            XLTYPE_STR => {
                // SAFETY: as above.
                let s = unsafe { op.val.str };
                if s.is_null() {
                    return Err("string XLOPER12 with a null pointer".into());
                }
                // SAFETY: a counted string always has its length word.
                let len = usize::from(unsafe { *s });
                if len > MAX_STR {
                    return Err(format!("string length {len} exceeds {MAX_STR}"));
                }
                // SAFETY: `len` code units follow the length word.
                let units = unsafe { std::slice::from_raw_parts(s.add(1), len) };
                Value::Str(String::from_utf16_lossy(units))
            }
            XLTYPE_MULTI => {
                // SAFETY: as above.
                let a = unsafe { op.val.array };
                if a.lparray.is_null() || a.rows <= 0 || a.columns <= 0 {
                    return Err(format!("invalid array: {}x{}", a.rows, a.columns));
                }
                let (rows, cols) = (a.rows as usize, a.columns as usize);
                let count = rows.checked_mul(cols).ok_or("array too large")?;
                let mut values = Vec::new();
                for i in 0..count {
                    // SAFETY: the array holds rows * columns initialised elements.
                    let cell = unsafe { a.lparray.add(i) };
                    // SAFETY: `cell` points into that array.
                    if unsafe { (*cell).xltype } & XLTYPE_MASK == XLTYPE_MULTI {
                        return Err("nested array".into());
                    }
                    // SAFETY: `cell` is an initialised element of the array.
                    values.push(unsafe { Value::read(cell) }?);
                }
                Value::Multi { rows, cols, values }
            }
            t => return Err(format!("unsupported xltype 0x{t:04x}")),
        })
    }

    /// Reads a block an add-in returned as `K%`. Null is `#NUM!`, as in Excel.
    ///
    /// # Safety
    /// `p` must be null or point to an FP12 (of any alignment) with all its cells.
    pub unsafe fn read_fp12(p: *const Fp12) -> Result<Value, String> {
        if p.is_null() {
            return Ok(Value::Err(ERR_NUM));
        }
        // SAFETY: the header is readable per this function's contract.
        let Fp12 { rows, columns } = unsafe { p.read_unaligned() };
        // Excel itself does not check this; a 0x0 block crashes it.
        let (Ok(rows @ 1..=MAX_ROWS), Ok(cols @ 1..=MAX_COLS)) =
            (usize::try_from(rows), usize::try_from(columns))
        else {
            return Err(format!("invalid FP12: {rows}x{columns}"));
        };
        let count = rows.checked_mul(cols).ok_or("FP12 too large")?;
        // SAFETY: the cells directly follow the header, which is one double long.
        let cell = |i| unsafe { p.cast::<f64>().add(1 + i).read_unaligned() };
        let values = (0..count).map(|i| Value::Num(cell(i))).collect();
        Ok(Value::Multi { rows, cols, values })
    }

    /// The number Excel puts into a `B` or `K%` argument. Text counts if it is a
    /// number, and an empty cell is 0.
    pub fn to_num(&self) -> Option<f64> {
        match self {
            Value::Num(n) => Some(*n),
            Value::Bool(b) => Some(f64::from(u8::from(*b))),
            Value::Str(s) => s.trim().parse().ok().filter(|n: &f64| n.is_finite()),
            Value::Missing | Value::Nil => Some(0.0),
            Value::Err(_) | Value::Multi { .. } | Value::Ref(_) | Value::Sheet(_) => None,
        }
    }

    /// Parses the ARG syntax of the command line.
    pub fn parse_arg(s: &str) -> Result<Value, String> {
        if let Some(fill) = s.strip_prefix("fill:") {
            return parse_fill(fill).ok_or_else(|| format!("cannot parse argument {s:?}"));
        }
        if let Some(inner) = s.strip_prefix('[').and_then(|r| r.strip_suffix(']')) {
            let grid: Vec<Vec<&str>> = split_quoted(inner, ';')
                .into_iter()
                .map(|row| split_quoted(row, ','))
                .collect();
            let (rows, cols) = (grid.len(), grid[0].len());
            if grid.iter().any(|r| r.len() != cols) {
                return Err(format!("rows of different length in {s}"));
            }
            let values = grid
                .into_iter()
                .flatten()
                .map(|cell| match cell.trim() {
                    "" => Ok(Value::Nil),
                    cell => parse_scalar(cell),
                })
                .collect::<Result<_, _>>()?;
            return Ok(Value::Multi { rows, cols, values });
        }
        if let Some(cells) = s.strip_prefix("ref:") {
            return parse_ref(cells)
                .map(Value::Ref)
                .ok_or_else(|| format!("cannot parse argument {s:?}"));
        }
        if s == "missing" {
            return Ok(Value::Missing);
        }
        parse_scalar(s)
    }
}

/// `A3` or `A1:A3`. Only column A has values.
fn parse_ref(s: &str) -> Option<Area> {
    let row = |cell: &str| cell.strip_prefix('A')?.parse::<i32>().ok()?.checked_sub(1);
    let (first, last) = s.split_once(':').unwrap_or((s, s));
    let (first_row, last_row) = (row(first)?, row(last)?);
    (0 <= first_row && first_row <= last_row && last_row < 1000).then_some(Area {
        first_row,
        last_row,
        first_column: 0,
        last_column: 0,
    })
}

/// `<rows>x<cols>:<value>`
fn parse_fill(s: &str) -> Option<Value> {
    let (size, cell) = s.split_once(':')?;
    let (rows, cols) = size.split_once('x')?;
    let (rows, cols) = (rows.parse().ok()?, cols.parse().ok()?);
    if !(1..=MAX_ROWS).contains(&rows) || !(1..=MAX_COLS).contains(&cols) {
        return None;
    }
    let values = vec![parse_scalar(cell).ok()?; rows.checked_mul(cols)?];
    Some(Value::Multi { rows, cols, values })
}

/// Splits on `sep` outside double quotes.
fn split_quoted(s: &str, sep: char) -> Vec<&str> {
    let mut quoted = false;
    s.split(|c| {
        quoted ^= c == '"';
        c == sep && !quoted
    })
    .collect()
}

fn parse_scalar(s: &str) -> Result<Value, String> {
    let text = s
        .strip_prefix("s:")
        .or_else(|| s.strip_prefix('"').and_then(|rest| rest.strip_suffix('"')));
    if let Some(text) = text {
        if text.encode_utf16().count() > MAX_STR {
            return Err("string argument is too long".into());
        }
        return Ok(Value::Str(text.into()));
    }
    match s {
        "true" => return Ok(Value::Bool(true)),
        "false" => return Ok(Value::Bool(false)),
        _ => {}
    }
    if let Some(code) = error_code(s) {
        return Ok(Value::Err(code));
    }
    match s.parse::<f64>() {
        Ok(n) if n.is_finite() => Ok(Value::Num(n)),
        _ => Err(format!("cannot parse argument {s:?}")),
    }
}

/// A host-side XLOPER12 together with the memory it points to.
///
/// The buffers are `Vec`s that are never resized, so moving this struct does not
/// move the payload.
pub struct OwnedOper {
    pub oper: Xloper12,
    _strings: Vec<Vec<u16>>,
    _cells: Vec<Xloper12>,
}

// SAFETY: the raw pointers only refer to buffers owned by the same struct.
unsafe impl Send for OwnedOper {}

impl OwnedOper {
    pub fn new(value: &Value) -> Self {
        let mut strings = Vec::new();
        let mut cells = Vec::new();
        let oper = match value {
            Value::Multi { rows, cols, values } => {
                cells = values.iter().map(|v| scalar(v, &mut strings)).collect();
                Xloper12 {
                    val: XlVal {
                        array: XlArray {
                            lparray: cells.as_mut_ptr(),
                            rows: *rows as i32,
                            columns: *cols as i32,
                        },
                    },
                    xltype: XLTYPE_MULTI,
                }
            }
            v => scalar(v, &mut strings),
        };
        Self {
            oper,
            _strings: strings,
            _cells: cells,
        }
    }

    /// Address of the payload, if the value has one.
    pub fn payload(&self) -> Option<usize> {
        payload(&self.oper)
    }
}

/// A host-side FP12.
pub struct OwnedFp12(Vec<f64>);

impl OwnedFp12 {
    /// `None` when Excel would show `#VALUE!` instead of calling the function:
    /// for an omitted argument, text that is not a number, or any error.
    pub fn new(value: &Value) -> Option<Self> {
        let single = std::slice::from_ref(value);
        let (rows, cols, cells) = match value {
            Value::Missing => return None,
            Value::Multi { rows, cols, values } => (*rows, *cols, values.as_slice()),
            _ => (1, 1, single),
        };
        let mut block = Vec::with_capacity(1 + cells.len());
        block.push(0.0);
        for cell in cells {
            block.push(cell.to_num()?);
        }
        let header = Fp12 {
            rows: rows as i32,
            columns: cols as i32,
        };
        // SAFETY: the first element has the size of the header.
        unsafe { block.as_mut_ptr().cast::<Fp12>().write(header) };
        Some(Self(block))
    }

    pub fn as_mut_ptr(&mut self) -> *mut Fp12 {
        self.0.as_mut_ptr().cast()
    }
}

/// Address of the string or array an XLOPER12 points to.
pub fn payload(op: &Xloper12) -> Option<usize> {
    match op.xltype & XLTYPE_MASK {
        // SAFETY: `xltype` says the string member is active.
        XLTYPE_STR => Some(unsafe { op.val.str } as usize),
        // SAFETY: `xltype` says the array member is active.
        XLTYPE_MULTI => Some(unsafe { op.val.array }.lparray as usize),
        _ => None,
    }
}

fn scalar(value: &Value, strings: &mut Vec<Vec<u16>>) -> Xloper12 {
    let (val, xltype) = match value {
        Value::Num(n) => (XlVal { num: *n }, XLTYPE_NUM),
        Value::Bool(b) => (
            XlVal {
                xbool: i32::from(*b),
            },
            XLTYPE_BOOL,
        ),
        Value::Err(e) => (XlVal { err: *e }, XLTYPE_ERR),
        Value::Missing => (XlVal { raw: [0; 3] }, XLTYPE_MISSING),
        Value::Str(s) => {
            let mut buf = vec![0u16];
            buf.extend(s.encode_utf16().take(MAX_STR));
            buf[0] = (buf.len() - 1) as u16;
            let val = XlVal {
                str: buf.as_mut_ptr(),
            };
            strings.push(buf);
            (val, XLTYPE_STR)
        }
        Value::Ref(area) => {
            let sref = XlSref {
                count: 1,
                area: *area,
            };
            (XlVal { sref }, XLTYPE_SREF)
        }
        Value::Sheet(sheet) => {
            let mref = XlMref {
                areas: std::ptr::null_mut(),
                sheet: *sheet,
            };
            (XlVal { mref }, XLTYPE_REF)
        }
        // Arrays never nest, so a nested one can only become an empty cell.
        Value::Nil | Value::Multi { .. } => return Xloper12::nil(),
    };
    Xloper12 { val, xltype }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn num(n: f64) -> Value {
        Value::Num(n)
    }

    #[test]
    fn parses_the_documented_argument_syntax() {
        let cases = [
            ("2", num(2.0)),
            ("-1.5e3", num(-1500.0)),
            ("\"Rust\"", Value::Str("Rust".into())),
            ("s:a \"b\"", Value::Str("a \"b\"".into())),
            ("\"\"", Value::Str(String::new())),
            ("true", Value::Bool(true)),
            ("false", Value::Bool(false)),
            ("#N/A", Value::Err(42)),
            ("#VALUE!", Value::Err(15)),
            ("#NUM!", Value::Err(36)),
            ("#DIV/0!", Value::Err(7)),
            ("missing", Value::Missing),
        ];
        for (text, want) in cases {
            assert_eq!(Value::parse_arg(text), Ok(want), "{text}");
        }
        for bad in [
            "",
            "Rust",
            "\"",
            "nan",
            "inf",
            "[1,2;3]",
            "[Rust]",
            "ref:A0",
            "ref:B1",
            "ref:A2:A1",
        ] {
            assert!(Value::parse_arg(bad).is_err(), "{bad}");
        }
    }

    #[test]
    fn parses_arrays() {
        assert_eq!(
            Value::parse_arg("[1,2;3,4]"),
            Ok(Value::Multi {
                rows: 2,
                cols: 2,
                values: vec![num(1.0), num(2.0), num(3.0), num(4.0)]
            })
        );
        assert_eq!(
            Value::parse_arg("[\"a;b,c\", true, ]"),
            Ok(Value::Multi {
                rows: 1,
                cols: 3,
                values: vec![Value::Str("a;b,c".into()), Value::Bool(true), Value::Nil]
            })
        );
    }

    #[test]
    fn parses_filled_arrays() {
        let value = Value::parse_arg("fill:2x3:1.5");
        assert_eq!(value, Value::parse_arg("[1.5,1.5,1.5;1.5,1.5,1.5]"));
        for bad in [
            "fill:",
            "fill:2:1",
            "fill:0x1:1",
            "fill:1x16385:1",
            "fill:2x2:x",
        ] {
            assert!(Value::parse_arg(bad).is_err(), "{bad}");
        }
    }

    #[test]
    fn fp12_round_trip() {
        let block = |arg: &str| OwnedFp12::new(&Value::parse_arg(arg).unwrap());
        for (arg, want) in [
            ("[1,2,3;4,5,6]", "[1,2,3;4,5,6]"),
            ("7", "[7]"),
            ("[1,;true,s:2]", "[1,0;1,2]"),
        ] {
            let mut block = block(arg).unwrap();
            // SAFETY: `block` is alive.
            let read = unsafe { Value::read_fp12(block.as_mut_ptr()) };
            assert_eq!(read, Value::parse_arg(want), "{arg}");
        }
        for refused in ["missing", "s:x", "[1,s:x]", "[1,#N/A]", "#N/A"] {
            assert!(block(refused).is_none(), "{refused}");
        }
        // SAFETY: null is allowed, and an invalid header is not followed.
        unsafe {
            assert_eq!(Value::read_fp12(std::ptr::null()), Ok(Value::Err(ERR_NUM)));
            for (rows, columns) in [(0, 0), (-1, 1), (1, 16_385)] {
                assert!(Value::read_fp12(&Fp12 { rows, columns }).is_err());
            }
        }
    }

    #[test]
    fn encodes_json() {
        assert_eq!(num(5.0).to_json(), r#"{"num":5.0}"#);
        assert_eq!(num(f64::NAN).to_json(), r##"{"err":"#NUM!"}"##);
        assert_eq!(Value::Err(7).to_json(), r##"{"err":"#DIV/0!"}"##);
        assert_eq!(
            Value::Str("a\"\\\n\u{1}한".into()).to_json(),
            r#"{"str":"a\"\\\n\u0001한"}"#
        );
        assert_eq!(
            Value::parse_arg("[1;]").unwrap().to_json(),
            r#"{"multi":{"rows":2,"cols":1,"values":[{"num":1.0},{"nil":true}]}}"#
        );
    }

    #[test]
    fn xloper_round_trip() {
        for arg in [
            "1.5",
            "s:",
            "s:한글",
            "true",
            "#N/A",
            "missing",
            "[1,s:x;,#REF!]",
            "ref:A3",
            "ref:A1:A9",
        ] {
            let value = Value::parse_arg(arg).unwrap();
            let owned = OwnedOper::new(&value);
            // SAFETY: `owned` keeps the payload alive.
            assert_eq!(unsafe { Value::read(&owned.oper) }, Ok(value), "{arg}");
        }
    }

    #[test]
    fn rejects_malformed_xlopers() {
        let mut op = Xloper12::nil();
        // SAFETY: null pointers and unknown types are checked before any use.
        unsafe {
            assert!(Value::read(std::ptr::null()).is_err());
            op.xltype = XLTYPE_STR;
            assert!(Value::read(&op).is_err());
            op.xltype = XLTYPE_MULTI;
            assert!(Value::read(&op).is_err());
            op.xltype = 0x0020;
            assert!(Value::read(&op).is_err());
        }
    }
}
