//! The few Windows functions the runtime needs besides Excel, with stand-ins that
//! keep it testable elsewhere.

#[cfg(windows)]
use core::ffi::c_void;
use std::time::{Duration, SystemTime, UNIX_EPOCH};

#[cfg(windows)]
mod win {
    use core::ffi::c_void;

    /// 100 ns steps since 1601.
    #[repr(C)]
    pub struct FileTime {
        pub low: u32,
        pub high: u32,
    }

    #[repr(C)]
    #[derive(Clone, Copy, Default)]
    pub struct SystemTime {
        pub year: u16,
        pub month: u16,
        pub day_of_week: u16,
        pub day: u16,
        pub hour: u16,
        pub minute: u16,
        pub second: u16,
        pub milliseconds: u16,
    }

    #[link(name = "kernel32")]
    extern "system" {
        pub fn OutputDebugStringW(text: *const u16);
        pub fn IsDebuggerPresent() -> i32;
        pub fn OpenFileMappingW(access: u32, inherit: i32, name: *const u16) -> *mut c_void;
        pub fn CloseHandle(handle: *mut c_void) -> i32;
        pub fn FileTimeToSystemTime(file: *const FileTime, system: *mut SystemTime) -> i32;
        pub fn GetModuleHandleExW(
            flags: u32,
            address: *const c_void,
            module: *mut *mut c_void,
        ) -> i32;
        pub fn FreeLibrary(module: *mut c_void) -> i32;
        pub fn SystemTimeToTzSpecificLocalTime(
            zone: *const c_void,
            utc: *const SystemTime,
            local: *mut SystemTime,
        ) -> i32;
    }
}

/// Writes a diagnostic line to the debugger, or to stderr outside Windows.
pub fn debug_output(message: &str) {
    #[cfg(windows)]
    {
        let text: Vec<u16> = message
            .encode_utf16()
            .chain([u16::from(b'\n'), 0])
            .collect();
        // SAFETY: the text is NUL-terminated and outlives the call.
        unsafe { win::OutputDebugStringW(text.as_ptr()) };
    }
    #[cfg(not(windows))]
    eprintln!("{message}");
}

/// Whether a debugger or a viewer such as DebugView receives [`debug_output`].
/// Asking is about 20 times cheaper than writing to nobody.
pub fn debug_listening() -> bool {
    #[cfg(windows)]
    {
        const FILE_MAP_READ: u32 = 4;
        // The shared memory that viewers create; see OutputDebugString.
        const BUFFER: &[u8; 13] = b"DBWIN_BUFFER\0";
        let name = BUFFER.map(u16::from);
        // SAFETY: the name is NUL-terminated, and the handle is closed once.
        unsafe {
            if win::IsDebuggerPresent() != 0 {
                return true;
            }
            let buffer = win::OpenFileMappingW(FILE_MAP_READ, 0, name.as_ptr());
            !buffer.is_null() && {
                win::CloseHandle(buffer);
                true
            }
        }
    }
    #[cfg(not(windows))]
    false
}

/// Keeps the DLL that contains this code in memory, also after Excel has unloaded it.
/// Threads need it, because their code would disappear. Dropping it releases nothing.
#[derive(Debug)]
pub struct ModuleReference {
    #[cfg(windows)]
    module: usize,
}

impl ModuleReference {
    /// `None` if Windows refuses, and always outside Windows.
    pub fn new() -> Option<Self> {
        #[cfg(windows)]
        {
            const FROM_ADDRESS: u32 = 4;
            let address = Self::new as *const c_void;
            let mut module = core::ptr::null_mut();
            // SAFETY: the address is in this module, and the result a live local.
            let ok = unsafe { win::GetModuleHandleExW(FROM_ADDRESS, address, &mut module) };
            (ok != 0).then_some(Self {
                module: module as usize,
            })
        }
        #[cfg(not(windows))]
        None
    }

    /// # Safety
    ///
    /// Somebody else must keep the DLL loaded until the current call into it returns, and
    /// no other thread may run its code any more.
    pub unsafe fn release(self) {
        #[cfg(windows)]
        // SAFETY: `new` has added this reference, and the rest is up to the caller.
        unsafe {
            win::FreeLibrary(self.module as *mut c_void)
        };
    }
}

/// `YYYY-MM-DD hh:mm:ss.mmm` in the user's time zone, or in UTC outside Windows.
pub fn format_local_time(time: SystemTime) -> String {
    let since_1970 = time.duration_since(UNIX_EPOCH).unwrap_or(Duration::ZERO);
    let [year, month, day, hour, minute, second, ms] =
        local_parts(since_1970).unwrap_or_else(|| utc_parts(since_1970));
    format!("{year:04}-{month:02}-{day:02} {hour:02}:{minute:02}:{second:02}.{ms:03}")
}

#[cfg(windows)]
fn local_parts(since_1970: Duration) -> Option<[u64; 7]> {
    const SECONDS_1601_TO_1970: u64 = 11_644_473_600;
    let ticks = (since_1970.as_secs() + SECONDS_1601_TO_1970) * 10_000_000
        + u64::from(since_1970.subsec_nanos() / 100);
    let file = win::FileTime {
        low: ticks as u32,
        high: (ticks >> 32) as u32,
    };
    let mut utc = win::SystemTime::default();
    let mut t = win::SystemTime::default();
    // SAFETY: all pointers refer to live locals; a null zone is the current one.
    let ok = unsafe {
        win::FileTimeToSystemTime(&file, &mut utc) != 0
            && win::SystemTimeToTzSpecificLocalTime(core::ptr::null(), &utc, &mut t) != 0
    };
    let parts = [t.year, t.month, t.day, t.hour, t.minute, t.second];
    let [year, month, day, hour, minute, second] = parts.map(u64::from);
    let ms = u64::from(t.milliseconds);
    ok.then_some([year, month, day, hour, minute, second, ms])
}

#[cfg(not(windows))]
fn local_parts(_: Duration) -> Option<[u64; 7]> {
    None
}

fn utc_parts(since_1970: Duration) -> [u64; 7] {
    let seconds = since_1970.as_secs();
    // Days since 1 March of year 0, so that leap days end a year and an era.
    let days = seconds / 86_400 + 719_468;
    let (era, day_of_era) = (days / 146_097, days % 146_097);
    let year_of_era =
        (day_of_era - day_of_era / 1460 + day_of_era / 36_524 - day_of_era / 146_096) / 365;
    let day_of_year = day_of_era - (365 * year_of_era + year_of_era / 4 - year_of_era / 100);
    let shifted_month = (5 * day_of_year + 2) / 153;
    let day = day_of_year - (153 * shifted_month + 2) / 5 + 1;
    let month = (shifted_month + 2) % 12 + 1;
    let year = era * 400 + year_of_era + u64::from(month <= 2);
    [
        year,
        month,
        day,
        seconds / 3600 % 24,
        seconds / 60 % 60,
        seconds % 60,
        u64::from(since_1970.subsec_millis()),
    ]
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn utc_dates() {
        let parts = |seconds| utc_parts(Duration::from_secs(seconds));
        assert_eq!(parts(0), [1970, 1, 1, 0, 0, 0, 0]);
        assert_eq!(parts(951_782_400), [2000, 2, 29, 0, 0, 0, 0]);
        assert_eq!(parts(1_709_251_199), [2024, 2, 29, 23, 59, 59, 0]);
        assert_eq!(parts(1_709_251_200), [2024, 3, 1, 0, 0, 0, 0]);
        assert_eq!(parts(4_102_444_800), [2100, 1, 1, 0, 0, 0, 0]);
    }

    #[test]
    fn local_time_is_within_a_day_of_utc() {
        let time = UNIX_EPOCH + Duration::from_millis(1_709_208_000_042);
        let text = format_local_time(time);
        assert_eq!(text.len(), "2024-02-29 12:00:00.042".len(), "{text}");
        assert!(
            text.starts_with("2024-02-") || text.starts_with("2024-03-01"),
            "{text}"
        );
        assert!(text.ends_with(".042"), "{text}");
    }
}
