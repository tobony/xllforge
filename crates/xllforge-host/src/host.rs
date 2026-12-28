//! The fake Excel: callback functions, registration table and memory tracking.
//! Independent of the operating system so that it can be tested anywhere.

use crate::abi::*;
use crate::dispatch::{self, Kind, Returned, Slot};
use crate::value::{json_str, payload, OwnedFp12, OwnedOper, Value};
use std::cell::Cell;
use std::collections::{BTreeMap, HashMap};
use std::ffi::c_void;
use std::sync::{Mutex, MutexGuard, PoisonError};
use std::thread::ThreadId;
use std::time::{Duration, Instant};

/// Resolves an export of the loaded add-in, like `GetProcAddress`.
pub type Resolver = Box<dyn Fn(&str) -> Option<usize> + Send>;
/// Receives each JSON line.
pub type Sink = Box<dyn FnMut(&str) + Send>;

const SHEET_NAME: &str = "[Mock]Sheet1";
const SHEET_ID: usize = 1;

#[derive(Clone)]
struct Registration {
    id: u32,
    address: usize,
    type_text: String,
    function: String,
}

/// An asynchronous call without an answer.
struct Pending {
    function: String,
    row: usize,
    canceled: bool,
}

thread_local! {
    /// Row of the function that this thread is calling.
    static CALLER: Cell<Option<usize>> = const { Cell::new(None) };
}

pub struct Host {
    module_path: String,
    resolve: Resolver,
    sink: Sink,
    registrations: Vec<Registration>,
    next_id: u32,
    /// Memory handed to the add-in and not yet released with `xlFree`.
    allocations: HashMap<usize, OwnedOper>,
    /// Column A of the only sheet: the result of the n-th call is in row n.
    cells: Vec<Value>,
    /// Asynchronous calls by handle.
    pending: HashMap<usize, Pending>,
    next_handle: usize,
    /// Addresses of the handlers by event.
    handlers: HashMap<i32, usize>,
    /// The thread that opens and closes the add-in.
    main: ThreadId,
    /// `xlAutoClose` has returned.
    closed: bool,
    /// Counts results instead of printing them.
    tally: Option<BTreeMap<String, usize>>,
    /// Number of `xlAutoFree12` calls so far.
    frees: usize,
    failed: bool,
}

/// Locks the host. Never held while add-in code runs, because the add-in calls
/// back into the host.
pub fn lock(host: &Mutex<Host>) -> MutexGuard<'_, Host> {
    host.lock().unwrap_or_else(PoisonError::into_inner)
}

impl Host {
    pub fn new(module_path: String, resolve: Resolver, sink: Sink) -> Self {
        Self {
            module_path,
            resolve,
            sink,
            registrations: Vec::new(),
            next_id: 1,
            allocations: HashMap::new(),
            cells: Vec::new(),
            pending: HashMap::new(),
            next_handle: 1,
            handlers: HashMap::new(),
            main: std::thread::current().id(),
            closed: false,
            tally: None,
            frees: 0,
            failed: false,
        }
    }

    /// Emits `{"event":"<event>"<fields>}`; `fields` starts with a comma.
    pub fn emit(&mut self, event: &str, fields: &str) {
        (self.sink)(&format!("{{\"event\":\"{event}\"{fields}}}"));
    }

    /// Emits an error event and makes the final exit code non-zero.
    pub fn error(&mut self, message: &str) {
        self.failed = true;
        self.emit("error", &format!(",\"message\":{}", json_str(message)));
    }

    pub fn failed(&self) -> bool {
        self.failed
    }

    /// Reports host memory the add-in never freed and functions still registered.
    pub fn report_leaks(&mut self) {
        let fields = format!(
            ",\"count\":{},\"registered\":{}",
            self.allocations.len(),
            self.registrations.len()
        );
        self.emit("leaks", &fields);
    }

    /// From now on, every callback is an error.
    pub fn set_closed(&mut self) {
        self.closed = true;
        if !self.pending.is_empty() {
            let count = self.pending.len();
            self.error(&format!("{count} asynchronous calls were never answered"));
        }
    }

    /// Takes the next cell for a call and returns its row.
    fn enter_cell(&mut self) -> usize {
        self.cells.push(Value::Nil);
        self.cells.len() - 1
    }

    /// Stores what the calling cell shows; of an array, only the first cell.
    fn set_cell(&mut self, row: usize, value: &Value) {
        self.cells[row] = match value {
            Value::Multi { values, .. } => values[0].clone(),
            value => value.clone(),
        };
    }

    /// Puts a result in its cell and reports it, or only counts it.
    fn show(&mut self, event: &str, function: &str, row: usize, value: &Value) {
        self.set_cell(row, value);
        let result = value.to_json();
        if let Some(tally) = &mut self.tally {
            *tally.entry(result).or_default() += 1;
            return;
        }
        let place = match event {
            "call" => String::new(),
            _ => format!(",\"cell\":\"A{}\"", row + 1),
        };
        let function = json_str(function);
        self.emit(
            event,
            &format!(",\"function\":{function}{place},\"result\":{result}"),
        );
    }

    /// Makes the handle of a new asynchronous call.
    fn new_handle(&mut self, function: &str, row: usize) -> Xloper12 {
        let handle = self.next_handle;
        self.next_handle += 1;
        let pending = Pending {
            function: function.into(),
            row,
            canceled: false,
        };
        self.pending.insert(handle, pending);
        let bigdata = XlBigData { handle, size: 0 };
        Xloper12 {
            val: XlVal { bigdata },
            xltype: XLTYPE_BIGDATA,
        }
    }

    /// `xlAsyncReturn`. Real Excel accepts unknown handles silently.
    ///
    /// # Safety
    /// As for [`callback`].
    unsafe fn async_return(&mut self, args: &[*mut Xloper12], res: *mut Xloper12) -> i32 {
        let [handle, value] = args else {
            self.error("xlAsyncReturn: wrong number of arguments");
            return XLRET_INV_COUNT;
        };
        // SAFETY: both are valid XLOPER12s per this function's contract.
        let (handle, value) = unsafe { (Value::read_handle(*handle), Value::read(*value)) };
        let (handle, value) = match (handle, value) {
            (Some(handle), Ok(value)) => (handle, value),
            (None, _) => {
                self.error("xlAsyncReturn: the first argument is not a handle");
                return XLRET_INV_XLOPER;
            }
            (_, Err(e)) => {
                self.error(&format!("xlAsyncReturn: {e}"));
                return XLRET_INV_XLOPER;
            }
        };
        if !res.is_null() {
            // Excel writes this, and not the documented TRUE.
            let result = Xloper12 {
                val: XlVal { raw: [0; 3] },
                xltype: 0,
            };
            // SAFETY: writable per this function's contract.
            unsafe { res.write_unaligned(result) };
        }
        let Some(call) = self.pending.remove(&handle) else {
            self.error("xlAsyncReturn: unknown handle, or answered twice");
            return XLRET_SUCCESS;
        };
        let event = if call.canceled { "ignored" } else { "async" };
        self.show(event, &call.function, call.row, &value);
        XLRET_SUCCESS
    }

    fn register_event(&mut self, procedure: &str, event: i32) -> Value {
        let fields = format!(",\"procedure\":{},\"number\":{event}", json_str(procedure));
        self.emit("register_event", &fields);
        match (self.resolve)(procedure) {
            Some(address) if [EVENT_ENDED, EVENT_CANCELED].contains(&event) => {
                self.handlers.insert(event, address);
                Value::Num(f64::from(event))
            }
            _ => {
                self.error(&format!(
                    "xlEventRegister: no export named {procedure:?} or no event {event}"
                ));
                Value::Num(0.0)
            }
        }
    }

    /// Replaces a reference by the values of its cells.
    fn dereference(&self, value: &Value) -> Value {
        let Value::Ref(area) = value else {
            return value.clone();
        };
        let cell = |row: i32| self.cells.get(row as usize).cloned().unwrap_or(Value::Nil);
        let mut values: Vec<_> = (area.first_row..=area.last_row).map(cell).collect();
        match values.len() {
            1 => values.remove(0),
            rows => Value::Multi {
                rows,
                cols: 1,
                values,
            },
        }
    }

    /// Writes `value` to `res`. Payloads are tracked until `xlFree`.
    ///
    /// # Safety
    /// `res` must be null or valid for writing one XLOPER12.
    unsafe fn give(&mut self, value: &Value, res: *mut Xloper12) {
        if res.is_null() {
            return;
        }
        let owned = OwnedOper::new(value);
        let mut oper = owned.oper;
        if let Some(address) = owned.payload() {
            oper.xltype |= XLBIT_XLFREE;
            self.allocations.insert(address, owned);
        }
        // SAFETY: `res` is valid for writes per this function's contract.
        unsafe { res.write_unaligned(oper) };
    }

    /// `xlFree`: releases the payload and nulls the pointer, as Excel does.
    ///
    /// # Safety
    /// `p` must be null or point to a valid, writable XLOPER12.
    unsafe fn free(&mut self, p: *mut Xloper12) {
        if p.is_null() {
            return;
        }
        // SAFETY: readable per this function's contract; see `Value::read` for
        // the alignment.
        let mut op = unsafe { p.read_unaligned() };
        let Some(address) = payload(&op).filter(|a| *a != 0) else {
            return;
        };
        if self.allocations.remove(&address).is_none() {
            self.error("xlFree called on memory the host does not own (or freed twice)");
            return;
        }
        // All-zero is a null pointer for both strings and arrays.
        op.val = XlVal { raw: [0; 3] };
        // SAFETY: writable per this function's contract.
        unsafe { p.write_unaligned(op) };
    }

    /// `xlfRegister` with decoded arguments: module, procedure, type text,
    /// function text, argument text, macro type, category, shortcut, help topic,
    /// function help and one help text for each argument.
    fn register(&mut self, args: &[Value]) -> Value {
        let text = |i: usize| match args.get(i) {
            Some(Value::Str(s)) => s.clone(),
            _ => String::new(),
        };
        let (procedure, type_text, args_text) = (text(1), text(2), text(4));
        // Excel falls back to the procedure name when function_text is omitted.
        let function = match text(3) {
            f if f.is_empty() => procedure.clone(),
            f => f,
        };
        let arg_help: Vec<String> = (10..args.len()).map(|i| json_str(&text(i))).collect();
        let fields = format!(
            ",\"procedure\":{},\"type_text\":{},\"function\":{},\"args\":{},\"category\":{},\"help\":{},\"arg_help\":[{}]",
            json_str(&procedure),
            json_str(&type_text),
            json_str(&function),
            json_str(&args_text),
            json_str(&text(6)),
            json_str(&text(9)),
            arg_help.join(",")
        );
        self.emit("register", &fields);

        if !text(0).eq_ignore_ascii_case(&self.module_path) {
            self.error(&format!("xlfRegister: wrong module path {:?}", text(0)));
            return Value::Err(ERR_VALUE);
        }
        let Some(address) = (self.resolve)(&procedure) else {
            self.error(&format!("xlfRegister: no export named {procedure:?}"));
            return Value::Err(ERR_VALUE);
        };
        let id = self.next_id;
        self.next_id += 1;
        self.registrations.push(Registration {
            id,
            address,
            type_text,
            function,
        });
        Value::Num(f64::from(id))
    }

    fn unregister(&mut self, id: &Value) -> Value {
        let found = self
            .registrations
            .iter()
            .position(|r| *id == Value::Num(f64::from(r.id)));
        match found {
            Some(i) => {
                let gone = self.registrations.remove(i);
                self.emit(
                    "unregister",
                    &format!(",\"function\":{}", json_str(&gone.function)),
                );
            }
            None => self.error(&format!("xlfUnregister: unknown id {}", id.to_json())),
        }
        Value::Bool(found.is_some())
    }
}

/// `xlCoerce` for plain values. `mask` holds the acceptable target types.
fn coerce(value: &Value, mask: u32) -> Option<Value> {
    let own = match value {
        Value::Num(_) => XLTYPE_NUM,
        Value::Str(_) => XLTYPE_STR,
        Value::Bool(_) => XLTYPE_BOOL,
        Value::Err(_) => XLTYPE_ERR,
        Value::Missing => XLTYPE_MISSING,
        Value::Nil => XLTYPE_NIL,
        Value::Multi { .. } => XLTYPE_MULTI,
        Value::Ref(_) => XLTYPE_SREF,
        Value::Sheet(_) => XLTYPE_REF,
    };
    if mask & own != 0 {
        return Some(value.clone());
    }
    if mask & (XLTYPE_NUM | XLTYPE_INT) != 0 {
        return value.to_num().map(Value::Num);
    }
    match value {
        Value::Num(n) if mask & XLTYPE_STR != 0 => Some(Value::Str(n.to_string())),
        Value::Bool(b) if mask & XLTYPE_STR != 0 => {
            Some(Value::Str(if *b { "TRUE" } else { "FALSE" }.into()))
        }
        Value::Num(n) if mask & XLTYPE_BOOL != 0 => Some(Value::Bool(*n != 0.0)),
        _ => None,
    }
}

/// Body of `MdCallBack12`.
///
/// # Safety
/// `args` must point to `count` pointers to valid XLOPER12s (it may be null when
/// `count` is 0), and `res` must be null or valid for writing one XLOPER12.
pub unsafe fn callback(
    host: &Mutex<Host>,
    xlfn: i32,
    count: i32,
    args: *const *mut Xloper12,
    res: *mut Xloper12,
) -> i32 {
    let mut host = lock(host);
    if host.closed {
        host.error(&format!("callback {xlfn} after xlAutoClose"));
        return XLRET_FAILED;
    }
    if !(0..=255).contains(&count) {
        host.error(&format!("callback {xlfn}: invalid argument count {count}"));
        return XLRET_INV_COUNT;
    }
    let args: &[*mut Xloper12] = match count {
        0 => &[],
        _ if args.is_null() => return XLRET_INV_XLOPER,
        // SAFETY: `count` pointers are readable per this function's contract.
        n => unsafe { std::slice::from_raw_parts(args, n as usize) },
    };

    if xlfn == XL_ASYNC_RETURN {
        // SAFETY: forwarded from the caller.
        return unsafe { host.async_return(args, res) };
    }
    if std::thread::current().id() != host.main && CALLER.get().is_none() {
        host.error(&format!(
            "callback {xlfn} on a thread that Excel did not call"
        ));
        return XLRET_FAILED;
    }
    // xlFree must not decode its arguments: that would hide a double free.
    if xlfn == XL_FREE {
        for p in args {
            // SAFETY: each argument is a valid XLOPER12 per the contract.
            unsafe { host.free(*p) };
        }
        return XLRET_SUCCESS;
    }
    if ![
        XL_ABORT,
        XL_GET_NAME,
        XL_COERCE,
        XL_SHEET_ID,
        XL_SHEET_NM,
        XL_EVENT_REGISTER,
        XLF_CALLER,
        XLF_REGISTER,
        XLF_UNREGISTER,
        XLF_SET_NAME,
    ]
    .contains(&xlfn)
    {
        host.emit("unhandled", &format!(",\"xlfn\":{xlfn}"));
        return XLRET_INV_XLFN;
    }

    let mut values = Vec::with_capacity(args.len());
    for p in args {
        // SAFETY: each argument is a valid XLOPER12 per the contract.
        match unsafe { Value::read(*p) } {
            Ok(v) => values.push(v),
            Err(e) => {
                host.error(&format!("callback {xlfn}: {e}"));
                return XLRET_INV_XLOPER;
            }
        }
    }
    let result = match (xlfn, values.as_slice()) {
        // Nobody presses Esc here.
        (XL_ABORT, []) => Value::Bool(false),
        (XL_GET_NAME, []) => Value::Str(host.module_path.clone()),
        // The real Excel crashes when these get a missing value.
        (XL_COERCE | XL_SHEET_ID, [Value::Missing, ..]) => {
            host.error(&format!("callback {xlfn}: the argument is missing"));
            return XLRET_INV_XLOPER;
        }
        (XL_COERCE, [value, rest @ ..]) if rest.len() <= 1 => {
            let mask = match rest.first() {
                Some(Value::Num(n)) => *n as u32,
                // Without a target type only references change, and there are none.
                _ => XLTYPE_MASK,
            };
            match coerce(&host.dereference(value), mask) {
                Some(v) => v,
                None => return XLRET_FAILED,
            }
        }
        (XL_EVENT_REGISTER, [Value::Str(procedure), Value::Num(event)]) => {
            host.register_event(procedure, *event as i32)
        }
        (XLF_CALLER, []) => match CALLER.get() {
            Some(row) => Value::Ref(Area {
                first_row: row as i32,
                last_row: row as i32,
                first_column: 0,
                last_column: 0,
            }),
            None => Value::Err(ERR_REF),
        },
        (XL_SHEET_NM, [Value::Ref(_)]) => Value::Str(SHEET_NAME.into()),
        (XL_SHEET_ID, [Value::Str(name)]) if name == SHEET_NAME => Value::Sheet(SHEET_ID),
        (XL_SHEET_NM | XL_SHEET_ID, [_]) => return XLRET_INV_XLOPER,
        (XLF_REGISTER, [_, _, _, ..]) => host.register(&values),
        (XLF_UNREGISTER, [id]) => host.unregister(id),
        // xlfSetName(name) without a value deletes the name.
        (XLF_SET_NAME, [_] | [_, _]) => Value::Bool(true),
        _ => {
            host.error(&format!(
                "callback {xlfn}: wrong number of arguments: {count}"
            ));
            return XLRET_INV_COUNT;
        }
    };
    // SAFETY: `res` is null or writable per this function's contract.
    unsafe { host.give(&result, res) };
    if let (XL_EVENT_REGISTER, Value::Num(id), false) = (xlfn, &result, res.is_null()) {
        // Excel gives a whole number, which can be negative.
        let result = Xloper12 {
            val: XlVal { w: -(*id as i32) },
            xltype: XLTYPE_INT,
        };
        // SAFETY: as above.
        unsafe { res.write_unaligned(result) };
    }
    XLRET_SUCCESS
}

/// Calls the handler of a calculation event, if the add-in has registered one.
///
/// # Safety
/// The registered procedures must take no arguments.
unsafe fn raise(host: &Mutex<Host>, event: i32) {
    let Some(address) = lock(host).handlers.get(&event).copied() else {
        return;
    };
    // SAFETY: event handlers have this signature by the XLL interface.
    let handler = unsafe {
        std::mem::transmute::<*const c_void, unsafe extern "system" fn()>(address as *const c_void)
    };
    // SAFETY: as above.
    unsafe { handler() };
}

/// Interrupts the calculation, as a key press does in Excel. Results of the calls so far
/// are reported as `ignored`.
///
/// # Safety
/// The event handlers of the add-in must take no arguments.
pub unsafe fn cancel(host: &Mutex<Host>) {
    for call in lock(host).pending.values_mut() {
        call.canceled = true;
    }
    lock(host).emit("cancel", "");
    // SAFETY: forwarded to the caller.
    unsafe {
        raise(host, EVENT_CANCELED);
        raise(host, EVENT_ENDED);
    }
}

/// Waits until every asynchronous call has been answered, then ends the calculation.
///
/// # Safety
/// The event handlers of the add-in must take no arguments.
pub unsafe fn wait(host: &Mutex<Host>, timeout: Duration) -> Result<(), String> {
    let end = Instant::now() + timeout;
    loop {
        let count = lock(host).pending.len();
        if count == 0 {
            break;
        }
        if Instant::now() > end {
            return Err(format!("{count} asynchronous calls were not answered"));
        }
        std::thread::sleep(Duration::from_millis(1));
    }
    // SAFETY: forwarded to the caller.
    unsafe { raise(host, EVENT_ENDED) };
    Ok(())
}

/// Calls a function `count` times from several threads and reports how often each result
/// came, in one `stress` event.
///
/// # Safety
/// As for [`call_function`], and the function must be thread-safe.
pub unsafe fn stress(
    host: &Mutex<Host>,
    threads: usize,
    count: usize,
    name: &str,
    args: &[Value],
    timeout: Duration,
) -> Result<(), String> {
    lock(host).tally = Some(BTreeMap::new());
    let next = std::sync::atomic::AtomicUsize::new(0);
    let one = || {
        while next.fetch_add(1, std::sync::atomic::Ordering::Relaxed) < count {
            // SAFETY: forwarded to the caller.
            unsafe { call_function(host, name, args) }?;
        }
        Ok(())
    };
    let called = std::thread::scope(|scope| {
        let threads: Vec<_> = (0..threads).map(|_| scope.spawn(one)).collect();
        threads
            .into_iter()
            .map(|t| t.join().unwrap_or_else(|_| Err("a thread panicked".into())))
            .collect::<Result<Vec<()>, String>>()
    });
    // SAFETY: forwarded to the caller.
    let waited = unsafe { wait(host, timeout) };
    let mut host = lock(host);
    let results: Vec<String> = host
        .tally
        .take()
        .unwrap_or_default()
        .iter()
        .map(|(result, count)| format!("{{\"count\":{count},\"result\":{result}}}"))
        .collect();
    let fields = format!(
        ",\"function\":{},\"results\":[{}]",
        json_str(name),
        results.join(",")
    );
    host.emit("stress", &fields);
    called.and(waited)
}

/// Calls a registered worksheet function the way a cell would and emits the
/// `call` event, plus `free` when the result was add-in memory.
///
/// # Safety
/// The registered type text must describe the real signature of the export.
pub unsafe fn call_function(host: &Mutex<Host>, name: &str, args: &[Value]) -> Result<(), String> {
    let (reg, free12) = {
        let host = lock(host);
        let reg = host
            .registrations
            .iter()
            .rev()
            .find(|r| r.function.eq_ignore_ascii_case(name))
            .cloned()
            .ok_or_else(|| format!("function {name:?} is not registered"))?;
        (reg, (host.resolve)("xlAutoFree12"))
    };
    let row = lock(host).enter_cell();
    let outer = CALLER.replace(Some(row));
    // SAFETY: forwarded to the caller.
    let result = unsafe { call_registered(host, name, args, &reg, row, free12) };
    CALLER.set(outer);
    result
}

/// # Safety
/// As for [`call_function`].
unsafe fn call_registered(
    host: &Mutex<Host>,
    name: &str,
    args: &[Value],
    reg: &Registration,
    row: usize,
    free12: Option<usize>,
) -> Result<(), String> {
    let (ret, kinds) = dispatch::parse_type_text(&reg.type_text)?;
    let expected = kinds.iter().filter(|k| **k != Kind::X).count();
    if args.len() > expected {
        return Err(format!(
            "{name} takes at most {expected} arguments, got {}",
            args.len()
        ));
    }
    // Everything below is by position in the type text, so the handle needs a place.
    let mut args = args.to_vec();
    if let Some(handle) = kinds.iter().position(|k| *k == Kind::X) {
        args.resize(args.len().max(handle), Value::Missing);
        args.insert(handle, Value::Missing);
    }
    let emit = |value: &Value| lock(host).show("call", &reg.function, row, value);
    // Only U arguments receive references.
    let args: Vec<Value> = args
        .iter()
        .zip(&kinds)
        .map(|(arg, kind)| match kind {
            Kind::U => arg.clone(),
            _ => lock(host).dereference(arg),
        })
        .collect();

    // Trailing arguments that were not given arrive as missing. `opers` and
    // `blocks` own the memory behind the pointers and outlive the call.
    let mut opers: Vec<OwnedOper> = (0..kinds.len())
        .map(|i| OwnedOper::new(args.get(i).unwrap_or(&Value::Missing)))
        .collect();
    let mut blocks = Vec::new();
    let mut slots = Vec::with_capacity(kinds.len());
    let mut handle = Xloper12::nil();
    // Only used through this pointer from here on, like the add-in does.
    let handle = &raw mut handle;
    for (i, kind) in kinds.iter().enumerate() {
        let arg = args.get(i).unwrap_or(&Value::Missing);
        match (kind, arg) {
            (Kind::Q | Kind::U, _) => slots.push(Slot::P((&raw mut opers[i].oper).cast())),
            (Kind::X | Kind::Nothing, _) => slots.push(Slot::P(handle.cast())),
            (Kind::K, _) => match OwnedFp12::new(arg) {
                Some(mut block) => {
                    slots.push(Slot::P(block.as_mut_ptr().cast()));
                    // Moves the Vec, not the memory it owns.
                    blocks.push(block);
                }
                None => {
                    emit(&Value::Err(ERR_VALUE));
                    return Ok(());
                }
            },
            // Excel converts B arguments itself and does not call the function
            // when that fails; an error value is passed through to the cell.
            (Kind::B, Value::Err(_)) => {
                emit(arg);
                return Ok(());
            }
            (Kind::B, _) => match arg.to_num() {
                Some(n) => slots.push(Slot::B(n)),
                None => {
                    emit(&Value::Err(ERR_VALUE));
                    return Ok(());
                }
            },
        }
    }

    if ret == Kind::Nothing {
        let mut host = lock(host);
        // SAFETY: `handle` points to a live local.
        unsafe { handle.write(host.new_handle(&reg.function, row)) };
        if host.tally.is_none() {
            let function = json_str(&reg.function);
            host.emit(
                "call",
                &format!(",\"function\":{function},\"result\":{{\"pending\":true}}"),
            );
        }
    }
    // SAFETY: the slots follow the registered type text, which describes the
    // export per this function's contract; `opers` and `blocks` keep the
    // pointers valid.
    let returned = unsafe { dispatch::call(reg.address as *const c_void, ret, &slots) }
        .ok_or("more than 4 arguments")?;
    let result = match returned {
        Returned::B(n) => {
            emit(&Value::Num(n));
            return Ok(());
        }
        // The answer comes later. The arguments and the handle are gone from here on.
        Returned::Nothing => {
            // SAFETY: `handle` points to a live local.
            unsafe { handle.write_volatile(Xloper12::nil()) };
            return Ok(());
        }
        // Excel copies the block and never gives it back.
        Returned::K(p) => {
            // SAFETY: the add-in returned a block that stays valid until its
            // next call.
            match unsafe { Value::read_fp12(p) } {
                Ok(v) => emit(&v),
                Err(e) => lock(host).error(&format!("{name} returned an invalid value: {e}")),
            }
            return Ok(());
        }
        // Excel shows #NUM! for a null result pointer.
        Returned::Q(p) if p.is_null() => {
            emit(&Value::Err(ERR_NUM));
            return Ok(());
        }
        Returned::Q(p) => p,
    };
    // SAFETY: the add-in returned a pointer to an XLOPER12 that stays valid
    // until xlAutoFree12.
    let (value, xltype) = unsafe { (Value::read(result), result.read_unaligned().xltype) };
    match value {
        Ok(v) => emit(&v),
        Err(e) => lock(host).error(&format!("{name} returned an invalid value: {e}")),
    }
    if xltype & XLBIT_XLFREE != 0 {
        // SAFETY: `result` is still valid; the add-in handed host memory back.
        unsafe { lock(host).free(result) };
    }
    if xltype & XLBIT_DLLFREE != 0 {
        let address = free12.ok_or("xlbitDLLFree is set but xlAutoFree12 is not exported")?;
        // SAFETY: xlAutoFree12 has this signature by the XLL interface.
        let free12 = unsafe {
            std::mem::transmute::<*const c_void, unsafe extern "system" fn(*mut Xloper12)>(
                address as *const c_void,
            )
        };
        // SAFETY: `result` came from the add-in with xlbitDLLFree set.
        unsafe { free12(result) };
        let mut host = lock(host);
        host.frees += 1;
        if host.tally.is_none() {
            let fields = format!(",\"count\":{}", host.frees);
            host.emit("free", &fields);
        }
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::sync::atomic::{AtomicUsize, Ordering};
    use std::sync::Arc;

    const MODULE: &str = r"C:\x\hello.xll";
    static FREED: AtomicUsize = AtomicUsize::new(0);

    extern "system" fn add(a: f64, b: f64) -> f64 {
        a + b
    }
    /// Echoes its argument in add-in memory.
    extern "system" fn echo(arg: *const Xloper12) -> *mut Xloper12 {
        // SAFETY: the host passes valid arguments.
        let value = unsafe { Value::read(arg) }.unwrap();
        let mut owned = Box::new(OwnedOper::new(&value));
        owned.oper.xltype |= XLBIT_DLLFREE;
        // `oper` is not at a known offset, so keep the box reachable via a map.
        let p: *mut Xloper12 = &mut owned.oper;
        ECHOED.lock().unwrap().insert(p as usize, owned);
        p
    }
    static ECHOED: Mutex<std::collections::BTreeMap<usize, Box<OwnedOper>>> =
        Mutex::new(std::collections::BTreeMap::new());
    extern "system" fn free12(p: *mut Xloper12) {
        assert!(ECHOED.lock().unwrap().remove(&(p as usize)).is_some());
        FREED.fetch_add(1, Ordering::SeqCst);
    }
    /// Returns its argument, or null if the last cell is not positive.
    extern "system" fn same(p: *mut Fp12) -> *mut Fp12 {
        // SAFETY: the host passes valid blocks.
        let last = unsafe {
            let cells = (*p).rows as usize * (*p).columns as usize;
            p.cast::<f64>().add(cells).read()
        };
        if last > 0.0 {
            p
        } else {
            std::ptr::null_mut()
        }
    }
    extern "system" fn empty_block() -> *mut Fp12 {
        static EMPTY: [i32; 4] = [0; 4];
        EMPTY.as_ptr().cast_mut().cast()
    }
    extern "system" fn null() -> *mut Xloper12 {
        std::ptr::null_mut()
    }

    fn new_host() -> (Mutex<Host>, Arc<Mutex<Vec<String>>>) {
        let lines = Arc::new(Mutex::new(Vec::new()));
        let sink = lines.clone();
        let resolve = |name: &str| match name {
            "xf_add" => Some(add as *const () as usize),
            "xf_echo" => Some(echo as *const () as usize),
            "xf_null" => Some(null as *const () as usize),
            "xf_same" => Some(same as *const () as usize),
            "xf_empty" => Some(empty_block as *const () as usize),
            "xlAutoFree12" => Some(free12 as *const () as usize),
            _ => None,
        };
        let host = Host::new(
            MODULE.into(),
            Box::new(resolve),
            Box::new(move |l| sink.lock().unwrap().push(l.into())),
        );
        (Mutex::new(host), lines)
    }

    fn excel(host: &Mutex<Host>, xlfn: i32, args: &[Value]) -> (i32, Xloper12) {
        let mut opers: Vec<OwnedOper> = args.iter().map(OwnedOper::new).collect();
        let ptrs: Vec<*mut Xloper12> = opers.iter_mut().map(|o| &raw mut o.oper).collect();
        let mut res = Xloper12::nil();
        // SAFETY: all pointers refer to live locals.
        let ret = unsafe { callback(host, xlfn, ptrs.len() as i32, ptrs.as_ptr(), &mut res) };
        (ret, res)
    }

    fn free(host: &Mutex<Host>, op: &mut Xloper12) {
        let args = [op as *mut Xloper12];
        // SAFETY: `op` is a live XLOPER12; xlFree has no result.
        let ret = unsafe { callback(host, XL_FREE, 1, args.as_ptr(), std::ptr::null_mut()) };
        assert_eq!(ret, XLRET_SUCCESS);
    }

    fn s(text: &str) -> Value {
        Value::Str(text.into())
    }

    fn register(host: &Mutex<Host>, procedure: &str, types: &str, name: &str) -> Value {
        let (ret, res) = excel(
            host,
            XLF_REGISTER,
            &[
                s(MODULE),
                s(procedure),
                s(types),
                s(name),
                s("a,b"),
                Value::Num(1.0),
                s("cat"),
                Value::Missing,
                Value::Missing,
                s("say \"hi\""),
                s("first"),
                s("last  "),
            ],
        );
        assert_eq!(ret, XLRET_SUCCESS);
        // SAFETY: `res` was just written by the host.
        unsafe { Value::read(&res) }.unwrap()
    }

    #[test]
    fn get_name_is_tracked_until_freed() {
        let (host, lines) = new_host();
        let (ret, mut res) = excel(&host, XL_GET_NAME, &[]);
        assert_eq!(ret, XLRET_SUCCESS);
        assert_eq!(res.xltype, XLTYPE_STR | XLBIT_XLFREE);
        // SAFETY: `res` was just written by the host.
        assert_eq!(unsafe { Value::read(&res) }, Ok(s(MODULE)));
        lock(&host).report_leaks();
        let mut stale = res;
        free(&host, &mut res);
        free(&host, &mut res); // nulled pointer: harmless, as in Excel
        assert!(!lock(&host).failed());
        lock(&host).report_leaks();
        free(&host, &mut stale); // a stale copy is a real double free
        assert!(lock(&host).failed());
        let lines = lines.lock().unwrap();
        assert_eq!(lines[0], r#"{"event":"leaks","count":1,"registered":0}"#);
        assert_eq!(lines[1], r#"{"event":"leaks","count":0,"registered":0}"#);
        assert!(lines[2].starts_with(r#"{"event":"error""#));
    }

    #[test]
    fn registers_calls_and_unregisters() {
        let (host, lines) = new_host();
        assert_eq!(register(&host, "xf_add", "BBB$", "XF.ADD"), Value::Num(1.0));
        assert_eq!(
            register(&host, "xf_echo", "QQ$", "XF.ECHO"),
            Value::Num(2.0)
        );
        assert_eq!(register(&host, "xf_null", "Q", "XF.NULL"), Value::Num(3.0));
        let call = |name: &str, args: &[&str]| {
            let args: Vec<Value> = args.iter().map(|a| Value::parse_arg(a).unwrap()).collect();
            // SAFETY: the type texts above match the functions.
            unsafe { call_function(&host, name, &args) }
        };
        call("XF.ADD", &["2", "3"]).unwrap();
        call("xf.add", &["2"]).unwrap();
        call("XF.ADD", &["#N/A", "1"]).unwrap();
        call("XF.ADD", &["s:x", "1"]).unwrap();
        call("XF.ECHO", &["[1,s:x]"]).unwrap();
        call("XF.ECHO", &[]).unwrap();
        call("XF.NULL", &[]).unwrap();
        assert!(call("XF.ADD", &["1", "2", "3"]).is_err());
        assert!(call("XF.NOPE", &[]).is_err());
        assert_eq!(FREED.load(Ordering::SeqCst), 2);
        let (_, res) = excel(&host, XLF_UNREGISTER, &[Value::Num(1.0)]);
        // SAFETY: `res` was just written by the host.
        assert_eq!(unsafe { Value::read(&res) }, Ok(Value::Bool(true)));
        assert!(call("XF.ADD", &["1", "2"]).is_err());
        assert_eq!(excel(&host, XLF_SET_NAME, &[s("XF.ADD")]).0, XLRET_SUCCESS);

        assert!(!lock(&host).failed());
        let want = [
            r#"{"event":"register","procedure":"xf_add","type_text":"BBB$","function":"XF.ADD","args":"a,b","category":"cat","help":"say \"hi\"","arg_help":["first","last  "]}"#,
            r#"{"event":"register","procedure":"xf_echo","type_text":"QQ$","function":"XF.ECHO","args":"a,b","category":"cat","help":"say \"hi\"","arg_help":["first","last  "]}"#,
            r#"{"event":"register","procedure":"xf_null","type_text":"Q","function":"XF.NULL","args":"a,b","category":"cat","help":"say \"hi\"","arg_help":["first","last  "]}"#,
            r#"{"event":"call","function":"XF.ADD","result":{"num":5.0}}"#,
            r#"{"event":"call","function":"XF.ADD","result":{"num":2.0}}"#,
            r##"{"event":"call","function":"XF.ADD","result":{"err":"#N/A"}}"##,
            r##"{"event":"call","function":"XF.ADD","result":{"err":"#VALUE!"}}"##,
            r#"{"event":"call","function":"XF.ECHO","result":{"multi":{"rows":1,"cols":2,"values":[{"num":1.0},{"str":"x"}]}}}"#,
            r#"{"event":"free","count":1}"#,
            r#"{"event":"call","function":"XF.ECHO","result":{"missing":true}}"#,
            r#"{"event":"free","count":2}"#,
            r##"{"event":"call","function":"XF.NULL","result":{"err":"#NUM!"}}"##,
            r#"{"event":"unregister","function":"XF.ADD"}"#,
        ];
        assert_eq!(*lines.lock().unwrap(), want);
    }

    #[test]
    fn calls_with_numeric_blocks() {
        let (host, lines) = new_host();
        register(&host, "xf_same", "K%K%$", "SAME");
        register(&host, "xf_empty", "K%", "EMPTY");
        lines.lock().unwrap().clear();
        let call = |name: &str, args: &[&str]| {
            let args: Vec<Value> = args.iter().map(|a| Value::parse_arg(a).unwrap()).collect();
            // SAFETY: the type texts above match the functions.
            unsafe { call_function(&host, name, &args) }.unwrap();
        };
        call("SAME", &["[1,;3,4]"]);
        call("SAME", &["5"]);
        call("SAME", &["0"]);
        call("SAME", &["[1,s:x]"]);
        call("SAME", &[]);
        assert!(!lock(&host).failed());
        call("EMPTY", &[]);
        assert!(lock(&host).failed());
        let same =
            |result: &str| format!(r#"{{"event":"call","function":"SAME","result":{result}}}"#);
        let want = [
            same(
                r#"{"multi":{"rows":2,"cols":2,"values":[{"num":1.0},{"num":0.0},{"num":3.0},{"num":4.0}]}}"#,
            ),
            same(r#"{"multi":{"rows":1,"cols":1,"values":[{"num":5.0}]}}"#),
            same(r##"{"err":"#NUM!"}"##),
            same(r##"{"err":"#VALUE!"}"##),
            same(r##"{"err":"#VALUE!"}"##),
            r#"{"event":"error","message":"EMPTY returned an invalid value: invalid FP12: 0x0"}"#
                .into(),
        ];
        assert_eq!(*lines.lock().unwrap(), want);
    }

    #[test]
    fn calls_come_from_cells_that_can_be_referenced() {
        /// Shows its caller, the sheet and what it got.
        extern "system" fn where_am_i(arg: *const Xloper12) -> *mut Xloper12 {
            let host = HOST.get().unwrap();
            let (_, caller) = excel(host, XLF_CALLER, &[]);
            // SAFETY: both were written by the host.
            let (caller, arg) = unsafe { (Value::read(&caller), Value::read(arg)) };
            let caller = caller.unwrap();
            let (_, mut name) = excel(host, XL_SHEET_NM, std::slice::from_ref(&caller));
            free(host, &mut name);
            let (status, sheet) = excel(host, XL_SHEET_ID, &[s(SHEET_NAME)]);
            assert_eq!((status, sheet.xltype), (XLRET_SUCCESS, XLTYPE_REF));
            let text = format!("{} {}", caller.to_json(), arg.unwrap().to_json());
            let mut owned = OwnedOper::new(&s(&text));
            let p: *mut Xloper12 = Box::leak(Box::new(owned.oper));
            std::mem::forget(std::mem::replace(&mut owned, OwnedOper::new(&Value::Nil)));
            p
        }
        static HOST: std::sync::OnceLock<Mutex<Host>> = std::sync::OnceLock::new();
        let lines = Arc::new(Mutex::new(Vec::new()));
        let sink = lines.clone();
        let host = HOST.get_or_init(|| {
            Mutex::new(Host::new(
                MODULE.into(),
                Box::new(|_| Some(where_am_i as *const () as usize)),
                Box::new(move |l| sink.lock().unwrap().push(l.into())),
            ))
        });
        register(host, "w", "QU", "W.REF");
        register(host, "w", "QQ", "W.VALUE");
        lines.lock().unwrap().clear();
        for (name, arg) in [("W.REF", "ref:A1"), ("W.VALUE", "ref:A9"), ("W.REF", "5")] {
            // SAFETY: the type texts match the function.
            unsafe { call_function(host, name, &[Value::parse_arg(arg).unwrap()]) }.unwrap();
        }
        let results: Vec<String> = lines.lock().unwrap().clone();
        assert!(
            results[0].contains(r#"{\"ref\":[0,0,0,0]} {\"ref\":[0,0,0,0]}"#),
            "{results:?}"
        );
        assert!(
            results[1].contains(r#"{\"ref\":[1,1,0,0]} {\"nil\":true}"#),
            "{results:?}"
        );
        assert!(
            results[2].contains(r#"{\"ref\":[2,2,0,0]} {\"num\":5.0}"#),
            "{results:?}"
        );
        // Outside a call there is no cell.
        // SAFETY: `res` was just written by the host.
        let caller = unsafe { Value::read(&excel(host, XLF_CALLER, &[]).1) };
        assert_eq!(caller, Ok(Value::Err(ERR_REF)));
        assert!(!lock(host).failed());
        assert_eq!(
            excel(host, XL_COERCE, &[Value::Missing]).0,
            XLRET_INV_XLOPER
        );
        assert!(lock(host).failed());
    }

    #[test]
    fn registering_a_missing_export_fails() {
        let (host, _) = new_host();
        assert_eq!(register(&host, "nope", "B", "X"), Value::Err(ERR_VALUE));
        assert!(lock(&host).failed());
    }

    #[test]
    fn unknown_callbacks_are_logged() {
        let (host, lines) = new_host();
        assert_eq!(excel(&host, 0x4008, &[]).0, XLRET_INV_XLFN);
        assert_eq!(
            *lines.lock().unwrap(),
            [r#"{"event":"unhandled","xlfn":16392}"#]
        );
    }

    #[test]
    fn coerces_simple_values() {
        let cases = [
            (s(" 2.5 "), XLTYPE_NUM, Some(Value::Num(2.5))),
            (s("x"), XLTYPE_NUM, None),
            (Value::Bool(true), XLTYPE_NUM, Some(Value::Num(1.0))),
            (Value::Num(5.0), XLTYPE_STR, Some(s("5"))),
            (
                Value::Num(5.0),
                XLTYPE_STR | XLTYPE_NUM,
                Some(Value::Num(5.0)),
            ),
            (Value::Num(5.0), XLTYPE_BOOL, Some(Value::Bool(true))),
            (Value::Err(7), XLTYPE_NUM, None),
        ];
        for (value, mask, want) in cases {
            assert_eq!(coerce(&value, mask), want, "{value:?} {mask:#x}");
        }
        let (host, _) = new_host();
        let (ret, mut res) = excel(&host, XL_COERCE, &[s("x")]);
        assert_eq!(
            (ret, res.xltype),
            (XLRET_SUCCESS, XLTYPE_STR | XLBIT_XLFREE)
        );
        free(&host, &mut res);
        let bad = [s("x"), Value::Num(f64::from(XLTYPE_NUM))];
        assert_eq!(excel(&host, XL_COERCE, &bad).0, XLRET_FAILED);
    }

    /// Functions of an asynchronous add-in. They need a host they can find.
    mod asynchronous {
        use super::*;
        use std::sync::OnceLock;

        static HOST: OnceLock<Mutex<Host>> = OnceLock::new();
        static LINES: Mutex<Vec<String>> = Mutex::new(Vec::new());
        static CANCELED: AtomicUsize = AtomicUsize::new(0);
        static ENDED: AtomicUsize = AtomicUsize::new(0);

        extern "system" fn canceled() {
            CANCELED.fetch_add(1, Ordering::SeqCst);
        }
        extern "system" fn ended() {
            ENDED.fetch_add(1, Ordering::SeqCst);
        }

        fn answer(handle: usize, value: &Value) {
            let mut value = OwnedOper::new(value);
            let mut handle = Xloper12 {
                val: XlVal {
                    bigdata: XlBigData { handle, size: 0 },
                },
                xltype: XLTYPE_BIGDATA,
            };
            let args = [&raw mut handle, &raw mut value.oper];
            let mut res = Xloper12::nil();
            // SAFETY: all pointers refer to live locals.
            let status = unsafe {
                callback(
                    HOST.get().unwrap(),
                    XL_ASYNC_RETURN,
                    2,
                    args.as_ptr(),
                    &mut res,
                )
            };
            assert_eq!((status, res.xltype), (XLRET_SUCCESS, 0));
        }

        /// Answers after some milliseconds with their number.
        extern "system" fn slow(ms: f64, handle: *const Xloper12) {
            // SAFETY: the host passes a handle.
            let handle = unsafe { Value::read_handle(handle) }.unwrap();
            std::thread::spawn(move || {
                std::thread::sleep(Duration::from_millis(ms as u64));
                answer(handle, &Value::Num(ms));
            });
        }

        fn take_lines() -> Vec<String> {
            std::mem::take(&mut LINES.lock().unwrap())
        }

        // One test, because all of it shares the host.
        #[test]
        fn life_of_asynchronous_calls() {
            let resolve = |name: &str| match name {
                "slow" => Some(slow as *const () as usize),
                "canceled" => Some(canceled as *const () as usize),
                "ended" => Some(ended as *const () as usize),
                _ => None,
            };
            let sink = |line: &str| LINES.lock().unwrap().push(line.into());
            let host = HOST.get_or_init(|| {
                Mutex::new(Host::new(MODULE.into(), Box::new(resolve), Box::new(sink)))
            });
            assert_ne!(
                register(host, "slow", ">BX$", "SLOW"),
                Value::Err(ERR_VALUE)
            );
            for (procedure, event) in [("canceled", EVENT_CANCELED), ("ended", EVENT_ENDED)] {
                let args = [s(procedure), Value::Num(f64::from(event))];
                let (status, id) = excel(host, XL_EVENT_REGISTER, &args);
                assert_eq!((status, id.xltype), (XLRET_SUCCESS, XLTYPE_INT));
            }
            take_lines();
            let call = |ms: f64| {
                // SAFETY: the type text matches the function.
                unsafe { call_function(host, "SLOW", &[Value::Num(ms)]) }.unwrap()
            };
            let limit = Duration::from_secs(30);
            call(1.0);
            // SAFETY (here and below): the handlers take no arguments.
            unsafe { wait(host, limit) }.unwrap();
            assert_eq!(ENDED.load(Ordering::SeqCst), 1);
            let pending = r#"{"event":"call","function":"SLOW","result":{"pending":true}}"#;
            let done = r#"{"event":"async","function":"SLOW","cell":"A1","result":{"num":1.0}}"#;
            assert_eq!(take_lines(), [pending, done]);

            call(50.0);
            // SAFETY: see above.
            unsafe { cancel(host) };
            assert_eq!(CANCELED.load(Ordering::SeqCst), 1);
            assert_eq!(ENDED.load(Ordering::SeqCst), 2);
            // SAFETY: see above.
            assert!(unsafe { wait(host, Duration::ZERO) }.is_err());
            // SAFETY: see above.
            unsafe { wait(host, limit) }.unwrap();
            let late = r#"{"event":"ignored","function":"SLOW","cell":"A2","result":{"num":50.0}}"#;
            assert_eq!(take_lines(), [pending, r#"{"event":"cancel"}"#, late]);

            // SAFETY: the function is thread-safe.
            unsafe { stress(host, 4, 200, "SLOW", &[Value::Num(2.0)], limit) }.unwrap();
            let all = r#"{"event":"stress","function":"SLOW","results":[{"count":200,"result":{"num":2.0}}]}"#;
            assert_eq!(take_lines(), [all]);
            assert!(!lock(host).failed());

            // What an add-in must not do.
            answer(1, &Value::Nil);
            assert!(take_lines()[0].contains("answered twice"));
            let other = std::thread::spawn(|| excel(HOST.get().unwrap(), XLF_CALLER, &[]).0);
            assert_eq!(other.join().unwrap(), XLRET_FAILED);
            assert!(take_lines()[0].contains("on a thread that Excel did not call"));
            call(100.0);
            lock(host).set_closed();
            assert!(take_lines()[1].contains("1 asynchronous calls were never answered"));
            assert_eq!(excel(host, XL_GET_NAME, &[]).0, XLRET_FAILED);
            assert!(take_lines()[0].contains("after xlAutoClose"));
        }
    }
}
