//! Plays Excel: finds the server through the registry and calls it like Excel does, on the
//! architecture of the test. This is the only check of the 32-bit calling convention.

use std::sync::atomic::AtomicI32;

use super::super::super::{self as rtd, Publisher, RtdSource, Subscription};
use super::*;

#[link(name = "ole32")]
extern "system" {
    fn CoInitializeEx(reserved: *mut c_void, model: u32) -> Hresult;
    fn CoUninitialize();
    fn CLSIDFromProgID(prog_id: *const u16, class: *mut Guid) -> Hresult;
    fn CoCreateInstance(
        class: *const Guid,
        outer: *mut c_void,
        context: u32,
        interface: *const Guid,
        object: *mut *mut c_void,
    ) -> Hresult;
}

#[link(name = "user32")]
extern "system" {
    fn PeekMessageW(message: *mut Message, window: Handle, min: u32, max: u32, remove: u32) -> i32;
    fn DispatchMessageW(message: *const Message) -> isize;
}

#[repr(C)]
struct Message {
    window: Handle,
    message: u32,
    w: usize,
    l: isize,
    time: u32,
    point: [i32; 2],
}

fn pump() {
    // SAFETY: the structure has the layout of MSG and is a live local.
    unsafe {
        let mut message = std::mem::zeroed::<Message>();
        while PeekMessageW(&mut message, null_mut(), 0, 0, 1) != 0 {
            DispatchMessageW(&message);
        }
    }
}

/// Excel's `IRTDUpdateEvent`, which counts.
#[repr(C)]
struct Event {
    vtable: *const UpdateEventVtable,
    references: AtomicI32,
    notified: AtomicI32,
}

impl Event {
    fn new() -> Self {
        Self {
            vtable: &EVENT,
            references: AtomicI32::new(1),
            notified: AtomicI32::new(0),
        }
    }

    fn counts(&self) -> (i32, i32) {
        let get = |n: &AtomicI32| n.load(Ordering::SeqCst);
        (get(&self.references), get(&self.notified))
    }
}

unsafe extern "system" fn event_query(
    this: *mut c_void,
    id: *const Guid,
    object: *mut *mut c_void,
) -> Hresult {
    // SAFETY: called with valid pointers only.
    unsafe {
        assert!(*id == IID_UPDATE_EVENT);
        *object = this;
        event_add_ref(this);
    }
    S_OK
}

unsafe extern "system" fn event_add_ref(this: *mut c_void) -> u32 {
    // SAFETY: called with the live test object only.
    let event = unsafe { &*this.cast::<Event>() };
    event.references.fetch_add(1, Ordering::SeqCst) as u32 + 1
}

unsafe extern "system" fn event_release(this: *mut c_void) -> u32 {
    // SAFETY: as above.
    let event = unsafe { &*this.cast::<Event>() };
    event.references.fetch_sub(1, Ordering::SeqCst) as u32 - 1
}

unsafe extern "system" fn event_notify(this: *mut UpdateEvent) -> Hresult {
    // SAFETY: as above.
    let event = unsafe { &*this.cast::<Event>() };
    event.notified.fetch_add(1, Ordering::SeqCst);
    S_OK
}

unsafe extern "system" fn event_get(_: *mut UpdateEvent, _: *mut i32) -> Hresult {
    unreachable!()
}

unsafe extern "system" fn event_put(_: *mut UpdateEvent, _: i32) -> Hresult {
    unreachable!()
}

unsafe extern "system" fn event_disconnect(_: *mut UpdateEvent) -> Hresult {
    unreachable!()
}

static EVENT: UpdateEventVtable = UpdateEventVtable {
    dispatch: DispatchVtable {
        unknown: UnknownVtable {
            query_interface: event_query,
            add_ref: event_add_ref,
            release: event_release,
        },
        get_type_info_count,
        get_type_info,
        get_ids_of_names,
        invoke,
    },
    update_notify: event_notify,
    get_heartbeat_interval: event_get,
    put_heartbeat_interval: event_put,
    disconnect: event_disconnect,
};

/// Our server, seen from outside.
struct Client(*mut c_void);

impl Client {
    fn create(prog_id: &str) -> Self {
        let mut class = Guid(0, 0, 0, [0; 8]);
        let mut object = null_mut();
        // SAFETY: all pointers are live.
        unsafe {
            assert_eq!(CLSIDFromProgID(wide(prog_id).as_ptr(), &mut class), S_OK);
            assert!(class == class_id(prog_id));
            let id = &IID_RTD_SERVER;
            let result = CoCreateInstance(&class, null_mut(), INPROC_SERVER, id, &mut object);
            assert_eq!(result, S_OK);
        }
        Self(object)
    }

    fn vtable(&self) -> &RtdServerVtable {
        // SAFETY: the object is live and has this interface.
        unsafe { &**self.0.cast::<*const RtdServerVtable>() }
    }

    fn id(&self, name: &str) -> (Hresult, i32) {
        let (name, mut id) = (wide(name), 0);
        let names = [name.as_ptr()];
        let method = self.vtable().dispatch.get_ids_of_names;
        // SAFETY: there is one name and one place.
        let result = unsafe { method(self.0, &IID_UNKNOWN, names.as_ptr(), 1, 0, &mut id) };
        (result, id)
    }

    /// Calls a method by name. The arguments are in their natural order.
    fn call(&self, name: &str, arguments: &[Variant]) -> Result<Variant, Hresult> {
        let (found, id) = self.id(name);
        assert_eq!(found, S_OK, "{name}");
        let mut values: Vec<Variant> = arguments.iter().rev().copied().collect();
        let mut arguments = Arguments {
            values: values.as_mut_ptr(),
            names: null_mut(),
            count: values.len() as u32,
            named: 0,
        };
        let mut result = make(VT_EMPTY, 0);
        let method = self.vtable().dispatch.invoke;
        // SAFETY: the arguments are valid variants.
        let status = unsafe {
            let (exception, position) = (null_mut(), null_mut());
            let id_null = Guid(0, 0, 0, [0; 8]);
            method(
                self.0,
                id,
                &id_null,
                0,
                1,
                &mut arguments,
                &mut result,
                exception,
                position,
            )
        };
        match status {
            S_OK => Ok(result),
            status => Err(status),
        }
    }

    fn start(&self, event: &Event) -> Result<i32, Hresult> {
        let mut argument = make(VT_DISPATCH, 0);
        argument.data.pointer = std::ptr::from_ref(event).cast_mut().cast();
        // SAFETY: the result is a number.
        self.call("ServerStart", &[argument])
            .map(|v| unsafe { v.data.scode })
    }

    fn connect(&self, topic: i32, texts: &[&str]) -> (Variant, i16) {
        let bound = Bound {
            count: texts.len() as u32,
            lower: 0,
        };
        let mut data = null_mut();
        let mut new_values = 0_i16;
        // SAFETY: the array gets as many texts as it has places, and is destroyed once.
        unsafe {
            let mut array = SafeArrayCreate(VT_VARIANT, 1, &bound);
            assert_eq!(SafeArrayAccessData(array, &mut data), S_OK);
            for (i, text) in texts.iter().enumerate() {
                let value = variant(Ok(XlValue::Str(text.to_string())));
                data.cast::<Variant>().add(i).write(value);
            }
            SafeArrayUnaccessData(array);
            let mut strings = make(VT_ARRAY | VT_VARIANT | VT_BYREF, 0);
            strings.data.pointer = (&raw mut array).cast();
            let mut flag = make(VT_BOOL | VT_BYREF, 0);
            flag.data.pointer = (&raw mut new_values).cast();
            let result = self.call("ConnectData", &[make(VT_I4, topic), strings, flag]);
            assert_eq!(SafeArrayDestroy(array), S_OK);
            (result.unwrap(), new_values)
        }
    }

    /// Numbers and values, as text.
    fn refresh(&self) -> Vec<(i32, String)> {
        let mut count = -1;
        let mut argument = make(VT_I4 | VT_BYREF, 0);
        argument.data.pointer = (&raw mut count).cast();
        let mut result = self.call("RefreshData", &[argument]).unwrap();
        assert_eq!(result.vt, VT_ARRAY | VT_VARIANT);
        let (mut upper, mut data) = ([0; 2], null_mut());
        // SAFETY: the array has two dimensions, whose size is checked before it is read.
        unsafe {
            let array = result.data.pointer;
            assert_eq!(SafeArrayGetDim(array), 2);
            SafeArrayGetUBound(array, 1, &mut upper[0]);
            SafeArrayGetUBound(array, 2, &mut upper[1]);
            assert_eq!(upper, [1, count - 1]);
            assert_eq!(SafeArrayAccessData(array, &mut data), S_OK);
            let cells = std::slice::from_raw_parts(data.cast::<Variant>(), 2 * count as usize);
            let topics = cells.chunks(2).map(|cell| {
                assert_eq!(cell[0].vt, VT_I4);
                (cell[0].data.scode, show(&cell[1]))
            });
            let topics = topics.collect();
            SafeArrayUnaccessData(array);
            assert_eq!(VariantClear(&mut result), S_OK);
            topics
        }
    }

    fn release(self) -> u32 {
        // SAFETY: the reference from `create`.
        unsafe { (self.vtable().dispatch.unknown.release)(self.0) }
    }
}

fn make(vt: u16, scode: i32) -> Variant {
    let mut variant = variant(Ok(XlValue::Nil));
    variant.vt = vt;
    variant.data.scode = scode;
    variant
}

fn show(value: &Variant) -> String {
    // SAFETY: the type says which member is used.
    unsafe {
        match value.vt {
            VT_EMPTY => "empty".into(),
            VT_R8 => value.data.number.to_string(),
            VT_BOOL => format!("bool {}", value.data.boolean),
            VT_ERROR => format!("error {:x}", value.data.scode),
            VT_BSTR => {
                let length = SysStringLen(value.data.bstr) as usize;
                let units = std::slice::from_raw_parts(value.data.bstr, length);
                String::from_utf16(units).unwrap()
            }
            other => panic!("type {other}"),
        }
    }
}

static PUBLISHERS: Mutex<Vec<Publisher>> = Mutex::new(Vec::new());
static DROPPED: AtomicUsize = AtomicUsize::new(0);

struct Guard;

impl Drop for Guard {
    fn drop(&mut self) {
        lock(&PUBLISHERS).clear();
        DROPPED.fetch_add(1, Ordering::SeqCst);
    }
}

const TEST: RtdSource = RtdSource::new("test", |topic, publisher| {
    if topic.get(1).is_some() {
        publisher.set(topic[1].as_str());
    }
    lock(&PUBLISHERS).push(publisher);
    Ok(Subscription::new(Guard))
});
const THREAD: RtdSource = RtdSource::new("thread", |_, publisher| {
    publisher.spawn(|publisher| {
        let mut n = 0;
        while publisher.is_connected() {
            n += 1;
            publisher.set(n);
        }
    })
});

fn open() -> String {
    rtd::configure("COM test_add-in of xllforge", vec![TEST, THREAD]);
    rtd::open();
    prepare().unwrap()
}

/// The entries of the registry that exist.
fn registered(prog_id: &str) -> usize {
    let class = guid_text(class_id(prog_id));
    let exists = |path: String, name: &str| {
        let (path, name) = (wide(&path), wide(name));
        // SAFETY: the texts are NUL-terminated, and all results may be null.
        let status = unsafe {
            let (kind, data, size) = (null_mut(), null_mut(), null_mut());
            RegGetValueW(
                CURRENT_USER,
                path.as_ptr(),
                name.as_ptr(),
                0xFFFF,
                kind,
                data,
                size,
            )
        };
        status == 0
    };
    usize::from(exists(format!("Software\\Classes\\{prog_id}"), OWNER))
        + usize::from(exists(format!("{CLASSES}\\{class}"), OWNER))
        + usize::from(exists(format!("{CLASSES}\\{class}\\InprocServer32"), ""))
}

/// One test, because the server is one per process and belongs to one thread.
#[test]
fn life_of_the_server() {
    // SAFETY: undone at the end, on the same thread.
    assert!(unsafe { CoInitializeEx(null_mut(), 2) } >= 0);

    let prog_id = open();
    assert_eq!(prog_id, "xllforge.COMtestaddinofxllforge");
    assert_eq!(registered(&prog_id), 3);
    // Another copy of the add-in in the same process must not share the class.
    let second = register("COM test_add-in of xllforge").ok().unwrap();
    assert_eq!(second.prog_id, "xllforge.COMtestaddinofxllforge.2");
    unregister(&second);
    assert_eq!(registered(&second.prog_id), 0);

    let event = Event::new();
    let server = Client::create(&prog_id);
    assert_eq!(server.id("connectdata"), (S_OK, 11));
    assert_eq!(server.id("Nothing"), (DISP_E_UNKNOWNNAME, -1));
    assert_eq!(server.start(&event), Ok(1));
    assert_eq!(event.counts(), (2, 0));
    // A second server cannot be started.
    let other = Client::create(&prog_id);
    assert_eq!(other.start(&event), Err(E_FAIL));
    assert_eq!(other.release(), 0);
    assert_eq!(event.counts(), (2, 0));
    // SAFETY: the answer is a number.
    let alive = server
        .call("Heartbeat", &[])
        .map(|v| unsafe { v.data.scode });
    assert_eq!(alive, Ok(1));
    assert_eq!(
        server.call("Heartbeat", &[make(VT_I4, 1)]).err(),
        Some(DISP_E_BADPARAMCOUNT)
    );
    assert_eq!(
        server.call("DisconnectData", &[make(VT_R8, 1)]).err(),
        Some(DISP_E_TYPEMISMATCH)
    );

    // Values at once and later, from other threads.
    let (mut first, new_values) = server.connect(1, &["test", "a", "한글 😀"]);
    assert_eq!((show(&first).as_str(), new_values), ("한글 😀", -1));
    // SAFETY: the text belongs to us.
    unsafe { VariantClear(&mut first) };
    let publisher = lock(&PUBLISHERS)[0].clone();
    std::thread::scope(|scope| {
        for _ in 0..4 {
            scope.spawn(|| (0..10_000).for_each(|i| publisher.set(i)));
        }
    });
    publisher.set(0.5);
    assert_eq!(
        event.counts(),
        (2, 0),
        "only the main thread may notify Excel"
    );
    pump();
    assert_eq!(event.counts(), (2, 1));
    assert_eq!(server.refresh(), [(1, "0.5".into())]);
    assert_eq!(server.refresh(), []);
    let check = |value: XlValue, shown: &str| {
        publisher.set(value);
        assert_eq!(server.refresh(), [(1, shown.into())]);
    };
    check(XlValue::Bool(true), "bool -1");
    check(XlValue::Str("text".into()), "text");
    check(XlValue::Err(XlError::NA), "error 800a07fa");
    check(XlValue::Err(XlError::Div0), "error 800a07d7");
    check(XlValue::Nil, "empty");
    check(XlValue::Int(3), "3");

    // Errors when connecting.
    let (unknown, _) = server.connect(2, &["nobody"]);
    assert_eq!(show(&unknown), "error 800a07df");
    let (waiting, _) = server.connect(3, &["test"]);
    assert_eq!(show(&waiting), "error 800a07fa");
    lock(&PUBLISHERS).clear();
    server.call("DisconnectData", &[make(VT_I4, 3)]).unwrap();
    assert_eq!(DROPPED.load(Ordering::SeqCst), 1);
    server.connect(4, &["thread"]);

    // The add-in is closed while Excel uses the server, and opened again.
    drop(publisher);
    rtd::close();
    assert_eq!(DROPPED.load(Ordering::SeqCst), 2);
    assert_eq!(registered(&prog_id), 0);
    assert!(is_started() && lock(&KEPT).is_some());
    pump();
    let mut values = server.refresh();
    values.sort();
    let error = || String::from("error 800a07df");
    assert_eq!(values, [(1, error()), (2, error()), (4, error())]);
    server.call("DisconnectData", &[make(VT_I4, 2)]).unwrap();
    assert_eq!(open(), prog_id);
    assert!(lock(&KEPT).is_none());
    pump();
    let values = server.refresh();
    assert!(values.contains(&(1, "한글 😀".into())), "{values:?}");

    // Excel ends the server.
    let notified = event.counts().1;
    server.call("ServerTerminate", &[]).unwrap();
    assert_eq!(event.counts(), (1, notified));
    assert_eq!(DROPPED.load(Ordering::SeqCst), 3);
    assert_eq!(server.release(), 0);

    // It can start again, also if it is released without being ended.
    let server = Client::create(&prog_id);
    assert_eq!(server.start(&event), Ok(1));
    server.connect(1, &["thread"]);
    assert_eq!(server.release(), 0);
    assert_eq!(event.counts().0, 1);
    rtd::close();
    assert!(!is_started() && lock(&KEPT).is_none());
    assert_eq!(OUTSTANDING.load(Ordering::SeqCst), 0);
    assert_eq!(registered(&prog_id), 0);
    // SAFETY: undoes the call at the beginning.
    unsafe { CoUninitialize() };
}
