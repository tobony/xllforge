//! Function descriptions and their registration with Excel.

use std::borrow::Cow;

use xllforge_sys::{self as sys, LPXLOPER12, XLOPER12};

use crate::export::exported_name;
use crate::raw::{OwnedOper, XlRef};
use crate::XlValue;

/// Excel rejects registration strings longer than this.
const MAX_REGISTER_TEXT: usize = 255;

/// How a value crosses the function boundary.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum AbiType {
    /// `f64` by value, type code `B`.
    Number,
    /// Pointer to an `XLOPER12`, type code `Q`.
    Oper,
    /// Pointer to an `FP12`, a block of doubles, type code `K%`.
    Matrix,
}

impl AbiType {
    pub const fn code(self) -> &'static str {
        match self {
            Self::Number => "B",
            Self::Oper => "Q",
            Self::Matrix => "K%",
        }
    }
}

/// Type text for a signature: return type, then arguments. The types must
/// describe the exported function itself, not the function it wraps.
pub fn type_text(ret: AbiType, args: &[AbiType]) -> String {
    std::iter::once(ret)
        .chain(args.iter().copied())
        .map(AbiType::code)
        .collect()
}

type Text = Cow<'static, str>;

/// Describes one worksheet function.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct FunctionSpec {
    procedure: Text,
    name: Text,
    type_text: Text,
    args: Text,
    category: Text,
    help: Text,
    arg_help: Vec<Text>,
}

impl FunctionSpec {
    /// `procedure` is the exported function, `name` is what users type in a cell.
    pub fn new(procedure: impl Into<Text>, name: impl Into<Text>) -> Self {
        Self {
            procedure: procedure.into(),
            name: name.into(),
            type_text: Text::default(),
            args: Text::default(),
            category: Text::default(),
            help: Text::default(),
            arg_help: Vec::new(),
        }
    }

    /// Sets the type text literally, for example `BBB$`.
    pub fn type_text(mut self, text: impl Into<Text>) -> Self {
        self.type_text = text.into();
        self
    }

    /// Sets the type text from the exported function's signature.
    pub fn signature(self, ret: AbiType, args: &[AbiType]) -> Self {
        self.type_text(type_text(ret, args))
    }

    /// Allows Excel to call the function from several threads at once.
    /// Call after setting the type text.
    pub fn thread_safe(self) -> Self {
        self.modifier('$')
    }

    /// Recalculates the function whenever the sheet recalculates.
    /// Call after setting the type text.
    pub fn volatile(self) -> Self {
        self.modifier('!')
    }

    fn modifier(mut self, code: char) -> Self {
        if !self.type_text.contains(code) {
            self.type_text.to_mut().push(code);
        }
        self
    }

    /// Comma-separated argument names for the Function Wizard.
    pub fn args(mut self, names: impl Into<Text>) -> Self {
        self.args = names.into();
        self
    }

    pub fn category(mut self, category: impl Into<Text>) -> Self {
        self.category = category.into();
        self
    }

    pub fn help(mut self, help: impl Into<Text>) -> Self {
        self.help = help.into();
        self
    }

    /// Adds the description of the next argument.
    pub fn arg_help(mut self, help: impl Into<Text>) -> Self {
        self.arg_help.push(help.into());
        self
    }

    /// Arguments of `xlfRegister`, in its documented order.
    fn register_args(&self, module: &str) -> Vec<OwnedOper> {
        let text = |s: &str| OwnedOper::text(s, MAX_REGISTER_TEXT);
        let optional = |s: &str| {
            if s.is_empty() {
                OwnedOper::new(&XlValue::Missing)
            } else {
                text(s)
            }
        };
        let mut args = vec![
            // A path may be longer than the other strings.
            OwnedOper::text(module, crate::MAX_STR_UNITS),
            text(exported_name(&self.procedure)),
            text(&self.type_text),
            text(&self.name),
            optional(&self.args),
            OwnedOper::new(&XlValue::Num(1.0)), // worksheet function
            optional(&self.category),
            optional(""), // shortcut
            optional(""), // help topic
            optional(&self.help),
        ];
        if let Some((last, others)) = self.arg_help.split_last() {
            args.extend(others.iter().map(|s| text(s)));
            // The Function Wizard cuts off the end of the last description.
            args.push(text(&format!("{last}  ")));
        }
        args
    }
}

/// A worksheet function defined with `#[xl_fn]`, which implements this for a
/// hidden type with the function's name. Use it to build a list by hand:
/// `<add as XlFunction>::spec()`.
pub trait XlFunction {
    fn spec() -> FunctionSpec;
}

/// Access to Excel's C API; replaced by a fake in tests.
pub(crate) trait Host {
    /// See [`sys::excel12v`]. The pointers must be valid for the call.
    fn call(&self, xlfn: i32, result: &mut XLOPER12, args: &mut [LPXLOPER12]) -> i32;
}

/// The Excel process this add-in is loaded into.
pub(crate) struct Excel;

impl Host for Excel {
    fn call(&self, xlfn: i32, result: &mut XLOPER12, args: &mut [LPXLOPER12]) -> i32 {
        // SAFETY: `call` below, the only caller, passes live values, and runs
        // only inside xlAutoOpen and xlAutoClose, where Excel accepts calls.
        unsafe { sys::excel12v(xlfn, result, args) }
    }
}

/// Calls Excel, copies the result and lets Excel free the original.
fn call(host: &dyn Host, xlfn: i32, args: &mut [OwnedOper]) -> Result<XlValue, i32> {
    let mut pointers: Vec<LPXLOPER12> = args.iter_mut().map(OwnedOper::as_ptr).collect();
    let mut result = XLOPER12::NIL;
    let status = host.call(xlfn, &mut result, &mut pointers);
    if status != sys::xlretSuccess {
        return Err(status);
    }
    // SAFETY: Excel reported success, so the result is valid until xlFree.
    let value = unsafe { XlRef::from_ptr(&result) }.to_value();
    // Excel does not mark results it owns. xlFree ignores those without a payload.
    let mut ignored = XLOPER12::NIL;
    host.call(sys::xlFree, &mut ignored, &mut [&mut result]);
    Ok(value)
}

struct Registered {
    id: f64,
    name: Text,
}

/// The functions currently registered with Excel.
#[derive(Default)]
pub struct Registry {
    registered: Vec<Registered>,
}

impl Registry {
    pub const fn new() -> Self {
        Self {
            registered: Vec::new(),
        }
    }

    /// Number of registered functions.
    pub fn len(&self) -> usize {
        self.registered.len()
    }

    pub fn is_empty(&self) -> bool {
        self.registered.is_empty()
    }

    /// Registers every function. One that Excel rejects is reported to the
    /// debugger and skipped. Returns whether the add-in is usable.
    pub(crate) fn open(&mut self, host: &dyn Host, specs: &[FunctionSpec]) -> bool {
        // Excel may open an add-in twice without closing it.
        self.close(host);
        let module = match call(host, sys::xlGetName, &mut []) {
            Ok(XlValue::Str(path)) => path,
            other => {
                sys::debug_output(&format!("xllforge: xlGetName failed: {other:?}"));
                return false;
            }
        };
        for spec in specs {
            match call(host, sys::xlfRegister, &mut spec.register_args(&module)) {
                Ok(XlValue::Num(id)) => {
                    self.registered.push(Registered {
                        id,
                        name: spec.name.clone(),
                    });
                }
                other => sys::debug_output(&format!(
                    "xllforge: cannot register {} ({}, {}): {other:?}",
                    spec.name, spec.procedure, spec.type_text
                )),
            }
        }
        specs.is_empty() || !self.is_empty()
    }

    /// Unregisters every function.
    pub(crate) fn close(&mut self, host: &dyn Host) {
        for Registered { id, name } in self.registered.drain(..) {
            // Failures are ignored: Excel is dropping the add-in anyway.
            let _ = call(
                host,
                sys::xlfUnregister,
                &mut [OwnedOper::new(&XlValue::Num(id))],
            );
            // xlfUnregister leaves the name behind; setting it to nothing deletes it.
            let _ = call(
                host,
                sys::xlfSetName,
                &mut [OwnedOper::text(&name, MAX_REGISTER_TEXT)],
            );
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::XlError;
    use std::cell::{Cell, RefCell};

    /// Records calls; hands out strings that must come back through xlFree.
    #[derive(Default)]
    struct FakeHost {
        calls: RefCell<Vec<(i32, Vec<XlValue>)>>,
        live_strings: RefCell<Vec<Box<[u16]>>>,
        freed: Cell<usize>,
        reject: Option<&'static str>,
        no_module_name: bool,
    }

    impl Host for FakeHost {
        fn call(&self, xlfn: i32, result: &mut XLOPER12, args: &mut [LPXLOPER12]) -> i32 {
            // SAFETY: `super::call` passes live values.
            let values: Vec<XlValue> = args
                .iter()
                .map(|&p| unsafe { XlRef::from_ptr(p) }.to_value())
                .collect();
            let mut set = |xltype, val| *result = XLOPER12 { val, xltype };
            match xlfn {
                sys::xlFree => {
                    // SAFETY: as above; the string arm is read only for strings.
                    let oper = unsafe { *args[0] };
                    if oper.base_type() == sys::xltypeStr {
                        let text = unsafe { oper.val.str };
                        let mut live = self.live_strings.borrow_mut();
                        let index = live.iter().position(|s| s.as_ptr() == text.cast_const());
                        live.remove(index.expect("xlFree of an unknown string"));
                    }
                    self.freed.set(self.freed.get() + 1);
                    return sys::xlretSuccess;
                }
                sys::xlGetName if self.no_module_name => return sys::xlretFailed,
                sys::xlGetName => {
                    let mut text = crate::raw::counted_utf16("C:\\add-ins\\한글.xll", 255);
                    set(
                        sys::xltypeStr,
                        sys::XLOPER12Val {
                            str: text.as_mut_ptr(),
                        },
                    );
                    self.live_strings.borrow_mut().push(text);
                }
                sys::xlfRegister => {
                    if self
                        .reject
                        .is_some_and(|name| values[3] == XlValue::Str(name.into()))
                    {
                        set(
                            sys::xltypeErr,
                            sys::XLOPER12Val {
                                err: sys::xlerrValue,
                            },
                        );
                    } else {
                        let id = 100.0 + self.count(sys::xlfRegister) as f64;
                        set(sys::xltypeNum, sys::XLOPER12Val { num: id });
                    }
                }
                _ => set(sys::xltypeBool, sys::XLOPER12Val { xbool: 1 }),
            }
            self.calls.borrow_mut().push((xlfn, values));
            sys::xlretSuccess
        }
    }

    impl FakeHost {
        fn count(&self, xlfn: i32) -> usize {
            self.calls
                .borrow()
                .iter()
                .filter(|(f, _)| *f == xlfn)
                .count()
        }

        fn args_of(&self, xlfn: i32) -> Vec<Vec<XlValue>> {
            let calls = self.calls.borrow();
            calls
                .iter()
                .filter(|(f, _)| *f == xlfn)
                .map(|(_, a)| a.clone())
                .collect()
        }
    }

    fn text(s: &str) -> XlValue {
        XlValue::Str(s.into())
    }

    fn specs() -> Vec<FunctionSpec> {
        vec![
            FunctionSpec::new("xf_add", "XF.ADD")
                .type_text("BBB$")
                .args("a,b")
                .category("xllforge")
                .help("Adds two numbers")
                .arg_help("First")
                .arg_help("Second"),
            FunctionSpec::new("xf_now", "XF.NOW").signature(AbiType::Oper, &[]),
        ]
    }

    #[test]
    fn type_text_derivation() {
        use crate::{FromXl, IntoXl};
        let number = <f64 as FromXl>::ABI;
        let ret = <f64 as IntoXl>::ABI;
        assert_eq!(type_text(ret, &[number, number]), "BBB");
        assert_eq!(
            type_text(<Result<f64, XlError> as IntoXl>::ABI, &[number]),
            "QB"
        );
        assert_eq!(
            type_text(<String as IntoXl>::ABI, &[<Option<f64> as FromXl>::ABI]),
            "QQ"
        );
        assert_eq!(type_text(<Vec<Vec<f64>> as IntoXl>::ABI, &[]), "Q");
        let matrix = <crate::XlMatrix as FromXl>::ABI;
        assert_eq!(type_text(matrix, &[matrix, number]), "K%K%B");

        let spec = FunctionSpec::new("p", "P")
            .signature(ret, &[number])
            .thread_safe();
        assert_eq!(spec.clone().thread_safe().type_text, "BB$");
        assert_eq!(spec.volatile().type_text, "BB$!");
    }

    #[test]
    fn open_registers_and_close_unregisters() {
        let host = FakeHost::default();
        let mut registry = Registry::new();
        assert!(registry.open(&host, &specs()));
        assert_eq!(registry.len(), 2);

        let registered = host.args_of(sys::xlfRegister);
        let expected = vec![
            text("C:\\add-ins\\한글.xll"),
            text("xf_add"),
            text("BBB$"),
            text("XF.ADD"),
            text("a,b"),
            XlValue::Num(1.0),
            text("xllforge"),
            XlValue::Missing,
            XlValue::Missing,
            text("Adds two numbers"),
            text("First"),
            text("Second  "),
        ];
        assert_eq!(registered[0], expected);
        assert_eq!(registered[1].len(), 10);
        assert_eq!(registered[1][4], XlValue::Missing);

        registry.close(&host);
        assert!(registry.is_empty());
        let ids = [vec![XlValue::Num(100.0)], vec![XlValue::Num(101.0)]];
        assert_eq!(host.args_of(sys::xlfUnregister), ids);
        assert_eq!(
            host.args_of(sys::xlfSetName),
            [vec![text("XF.ADD")], vec![text("XF.NOW")]]
        );

        // Every successful result went back to the host exactly once.
        assert!(host.live_strings.borrow().is_empty());
        assert_eq!(host.freed.get(), host.calls.borrow().len());
    }

    #[test]
    fn reopening_does_not_register_twice() {
        let host = FakeHost::default();
        let mut registry = Registry::new();
        registry.open(&host, &specs());
        registry.open(&host, &specs());
        assert_eq!(registry.len(), 2);
        assert_eq!(host.count(sys::xlfUnregister), 2);
    }

    #[test]
    fn rejected_function_is_skipped() {
        let host = FakeHost {
            reject: Some("XF.ADD"),
            ..Default::default()
        };
        let mut registry = Registry::new();
        assert!(registry.open(&host, &specs()));
        assert_eq!(registry.len(), 1);
    }

    #[test]
    fn open_fails_without_module_path_or_any_function() {
        let host = FakeHost {
            no_module_name: true,
            ..Default::default()
        };
        assert!(!Registry::new().open(&host, &specs()));
        assert_eq!(host.count(sys::xlfRegister), 0);

        let host = FakeHost {
            reject: Some("XF.ADD"),
            ..Default::default()
        };
        assert!(!Registry::new().open(&host, &specs()[..1]));
    }

    #[test]
    fn long_help_is_cut_to_the_limit() {
        let host = FakeHost::default();
        let spec = FunctionSpec::new("p", "P")
            .type_text("Q")
            .help("h".repeat(300));
        Registry::new().open(&host, &[spec]);
        assert_eq!(host.args_of(sys::xlfRegister)[0][9], text(&"h".repeat(255)));
    }
}
