//! Example add-in: plain Rust functions made available to Excel with `#[xl_fn]`.

#![forbid(unsafe_code)]

use xllforge::{xl_fn, XlError, XlFailure, XlMatrix, MAX_ROWS};

#[xl_fn(
    name = "XF.ADD",
    export = "xf_add",
    category = "xllforge",
    help = "Adds two numbers",
    thread_safe,
    args(a = "First number", b = "Second number")
)]
fn add(a: f64, b: f64) -> f64 {
    a + b
}

#[xl_fn(
    name = "XF.HELLO",
    category = "xllforge",
    help = "Greets someone by name",
    thread_safe
)]
fn hello(name: String) -> String {
    format!("Hello, {name}!")
}

#[xl_fn(
    name = "XF.SAFEDIV",
    category = "xllforge",
    help = "Divides a by b, or returns #DIV/0!",
    thread_safe
)]
fn safediv(a: f64, b: f64) -> Result<f64, XlFailure> {
    if b == 0.0 {
        // The cell shows #DIV/0!, and =XF.LASTERROR() the message.
        return Err(XlFailure::new(
            XlError::Div0,
            format!("cannot divide {a} by 0"),
        ));
    }
    Ok(a / b)
}

const MAX_PRESSURE: f64 = 100.0;

#[xl_fn(
    name = "XF.HEAD",
    category = "xllforge",
    help = "Height in m of the water column that causes a pressure",
    thread_safe,
    args(pressure = "Pressure in MPa, 0 to 100")
)]
fn head(pressure: f64) -> Result<f64, XlFailure> {
    if !(0.0..=MAX_PRESSURE).contains(&pressure) {
        let message = format!("pressure {pressure} MPa is outside 0..{MAX_PRESSURE}");
        return Err(XlFailure::new(XlError::Num, message));
    }
    // Density of water at 20 degrees Celsius in kg/m3, standard gravity in m/s2.
    Ok(pressure * 1e6 / (998.2 * 9.80665))
}

#[xl_fn(
    name = "XF.SUM",
    category = "xllforge",
    help = "Adds up a range of numbers",
    thread_safe
)]
fn sum(range: Vec<Vec<f64>>) -> f64 {
    range.iter().flatten().sum()
}

#[xl_fn(
    name = "XF.SEQ",
    category = "xllforge",
    help = "Returns a column with the numbers 1 to n",
    thread_safe
)]
fn seq(n: i32) -> Result<Vec<f64>, XlError> {
    match usize::try_from(n) {
        Ok(1..=MAX_ROWS) => Ok((1..=n).map(f64::from).collect()),
        _ => Err(XlError::Num),
    }
}

#[xl_fn(
    name = "XF.DEFAULT",
    category = "xllforge",
    help = "Adds y to x; y is 10 when omitted",
    thread_safe
)]
fn default(x: f64, y: Option<f64>) -> f64 {
    x + y.unwrap_or(10.0)
}

// Returning a plain f64 would show #NUM! instead: a double cannot carry an error.
#[xl_fn(
    name = "XF.PANIC",
    category = "xllforge",
    help = "Panics on purpose; the cell shows #VALUE!",
    thread_safe
)]
fn panic_demo() -> Result<f64, XlError> {
    panic!("deliberate panic from XF.PANIC")
}

// XlMatrix arrives as one block of numbers, which is faster than XF.SUM.
#[xl_fn(
    name = "XF.MSUM",
    category = "xllforge",
    help = "Adds up a range of numbers, passed as one block",
    thread_safe
)]
fn msum(matrix: XlMatrix) -> f64 {
    matrix.values().iter().sum()
}

#[xl_fn(
    name = "XF.SCALE",
    category = "xllforge",
    help = "Multiplies every cell of a range by k",
    thread_safe
)]
fn scale(matrix: XlMatrix, k: f64) -> XlMatrix {
    matrix.map(|x| x * k)
}

#[xl_fn(
    name = "XF.RATIO",
    category = "xllforge",
    help = "Divides a by b, cell by cell when given ranges",
    thread_safe,
    broadcast
)]
fn ratio(a: f64, b: f64) -> Result<f64, XlFailure> {
    safediv(a, b)
}

// Runs on a thread of the add-in, so that Excel can calculate other cells meanwhile and
// react to the keyboard. A real function would wait for a server or a database.
#[cfg(feature = "async")]
#[xl_fn(
    name = "XF.SLOWADD",
    category = "xllforge",
    help = "Adds two numbers after a while, without blocking Excel",
    async,
    args(milliseconds = "Time to wait, 0 to 60000")
)]
fn slow_add(
    a: f64,
    b: f64,
    milliseconds: f64,
    cancel: xllforge::CancelToken,
) -> Result<f64, XlFailure> {
    if !(0.0..=60_000.0).contains(&milliseconds) {
        let message = format!("cannot wait {milliseconds} ms, only 0 to 60000");
        return Err(XlFailure::new(XlError::Num, message));
    }
    let time = std::time::Duration::from_millis(milliseconds as u64);
    if cancel.wait(time) {
        // Excel ignores the result of a canceled calculation and calls again later.
        return Err(XlError::NA.into());
    }
    Ok(a + b)
}

#[cfg(feature = "rtd")]
use xllforge::rtd::{Publisher, RtdSource, Subscription};

// Real-time data. All cells with the same interval share one topic, and so one thread.
#[cfg(feature = "rtd")]
static TICK: RtdSource = RtdSource::new("tick", start_ticking);

/// Excel needs a topic that no other cell uses yet.
#[cfg(feature = "rtd")]
fn start_ticking(topic: &[String], publisher: Publisher) -> Result<Subscription, XlFailure> {
    let milliseconds: u64 = topic[0]
        .parse()
        .map_err(|_| "the interval is not a number")?;
    let interval = std::time::Duration::from_millis(milliseconds);
    publisher.set(0);
    publisher.spawn(move |publisher| {
        let mut count = 0.0;
        // Ends when the last cell with this topic is gone.
        while !publisher.wait(interval) {
            count += 1.0;
            publisher.set(count);
        }
    })
}

#[cfg(feature = "rtd")]
#[xl_fn(
    name = "XF.TICK",
    category = "xllforge",
    help = "Counts up by itself, without recalculation",
    args(milliseconds = "Time between two numbers, 10 to 60000")
)]
fn tick(milliseconds: i32) -> Result<xllforge::XlValue, XlFailure> {
    if !(10..=60_000).contains(&milliseconds) {
        let message = format!("cannot count every {milliseconds} ms, only 10 to 60000");
        return Err(XlFailure::new(XlError::Num, message));
    }
    TICK.value(&[&milliseconds.to_string()])
}

xllforge::addin! {
    name: "xllforge hello",
    functions: [
        add, hello, safediv, sum, seq, default, panic_demo, msum, scale, ratio, head,
        #[cfg(feature = "async")]
        slow_add,
        #[cfg(feature = "rtd")]
        tick,
    ],
    // Adds XF.LASTERROR and XF.ERRORS.
    diagnostics: "XF",
    #[cfg(feature = "rtd")]
    rtd: [TICK],
}

#[cfg(test)]
mod tests {
    use super::*;
    use xllforge::{FunctionSpec, XlFunction};

    #[test]
    fn registrations() {
        let spec = |procedure: &'static str, name: &'static str, types: &'static str| {
            FunctionSpec::new(procedure, name)
                .type_text(types)
                .category("xllforge")
        };
        assert_eq!(
            [
                <add as XlFunction>::spec(),
                <hello as XlFunction>::spec(),
                <safediv as XlFunction>::spec(),
                <sum as XlFunction>::spec(),
                <seq as XlFunction>::spec(),
                <default as XlFunction>::spec(),
                <panic_demo as XlFunction>::spec(),
                <msum as XlFunction>::spec(),
                <scale as XlFunction>::spec(),
                <ratio as XlFunction>::spec(),
                <head as XlFunction>::spec(),
            ],
            [
                spec("xf_add", "XF.ADD", "BBB$")
                    .args("a,b")
                    .help("Adds two numbers")
                    .arg_help("First number")
                    .arg_help("Second number"),
                spec("xf_hello", "XF.HELLO", "QQ$")
                    .args("name")
                    .help("Greets someone by name"),
                spec("xf_safediv", "XF.SAFEDIV", "QQQ$")
                    .args("a,b")
                    .help("Divides a by b, or returns #DIV/0!"),
                spec("xf_sum", "XF.SUM", "QQ$")
                    .args("range")
                    .help("Adds up a range of numbers"),
                spec("xf_seq", "XF.SEQ", "QQ$")
                    .args("n")
                    .help("Returns a column with the numbers 1 to n"),
                spec("xf_default", "XF.DEFAULT", "QQQ$")
                    .args("x,[y]")
                    .help("Adds y to x; y is 10 when omitted"),
                spec("xf_panic", "XF.PANIC", "Q$")
                    .help("Panics on purpose; the cell shows #VALUE!"),
                spec("xf_msum", "XF.MSUM", "BK%$")
                    .args("matrix")
                    .help("Adds up a range of numbers, passed as one block"),
                spec("xf_scale", "XF.SCALE", "K%K%B$")
                    .args("matrix,k")
                    .help("Multiplies every cell of a range by k"),
                spec("xf_ratio", "XF.RATIO", "QQQ$")
                    .args("a,b")
                    .help("Divides a by b, cell by cell when given ranges"),
                spec("xf_head", "XF.HEAD", "QQ$")
                    .args("pressure")
                    .help("Height in m of the water column that causes a pressure")
                    .arg_help("Pressure in MPa, 0 to 100"),
            ]
        );
    }

    #[cfg(feature = "rtd")]
    #[test]
    fn tick_is_an_ordinary_function() {
        // Excel offers no real-time data to thread-safe functions.
        let types = <tick as XlFunction>::spec().type_text("QQ");
        assert_eq!(<tick as XlFunction>::spec(), types);
        assert_eq!(tick(5).unwrap_err().error(), XlError::Num);
        // Without Excel there is a message instead of a value.
        assert!(tick(500).unwrap_err().message().contains("real-time data"));
    }

    #[cfg(feature = "async")]
    #[test]
    fn slow_add_waits_and_can_be_canceled() {
        use xllforge::CancelToken;
        let types = <slow_add as XlFunction>::spec().type_text(">QQQX$");
        assert_eq!(<slow_add as XlFunction>::spec(), types);
        assert_eq!(slow_add(2.0, 3.0, 1.0, CancelToken::default()), Ok(5.0));
        let canceled = slow_add(2.0, 3.0, 60_000.0, CancelToken::canceled());
        assert_eq!(canceled, Err(XlError::NA.into()));
        assert!(slow_add(2.0, 3.0, -1.0, CancelToken::default()).is_err());
    }
}
