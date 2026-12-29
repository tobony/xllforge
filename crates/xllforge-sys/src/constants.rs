//! Numeric constants of the C API.

// Value types (the xltype field).
pub const xltypeNum: u32 = 0x0001;
pub const xltypeStr: u32 = 0x0002;
pub const xltypeBool: u32 = 0x0004;
pub const xltypeRef: u32 = 0x0008;
pub const xltypeErr: u32 = 0x0010;
pub const xltypeFlow: u32 = 0x0020;
pub const xltypeMulti: u32 = 0x0040;
pub const xltypeMissing: u32 = 0x0080;
pub const xltypeNil: u32 = 0x0100;
pub const xltypeSRef: u32 = 0x0400;
pub const xltypeInt: u32 = 0x0800;
pub const xltypeBigData: u32 = xltypeStr | xltypeInt;
/// Selects the type and drops the ownership bits.
pub const xltypeMask: u32 = 0x0FFF;

/// Set by the add-in on a returned value whose payload Excel allocated.
pub const xlbitXLFree: u32 = 0x1000;
/// Set by the add-in on a returned value that Excel must hand to xlAutoFree12.
pub const xlbitDLLFree: u32 = 0x4000;

// Worksheet errors.
pub const xlerrNull: i32 = 0;
pub const xlerrDiv0: i32 = 7;
pub const xlerrValue: i32 = 15;
pub const xlerrRef: i32 = 23;
pub const xlerrName: i32 = 29;
pub const xlerrNum: i32 = 36;
pub const xlerrNA: i32 = 42;
pub const xlerrGettingData: i32 = 43;

// Flow-control kinds.
pub const xlflowHalt: u8 = 1;
pub const xlflowGoto: u8 = 2;
pub const xlflowRestart: u8 = 8;
pub const xlflowPause: u8 = 16;
pub const xlflowResume: u8 = 64;

// Status codes returned by the callback.
pub const xlretSuccess: i32 = 0;
pub const xlretAbort: i32 = 1;
pub const xlretInvXlfn: i32 = 2;
pub const xlretInvCount: i32 = 4;
pub const xlretInvXloper: i32 = 8;
pub const xlretStackOvfl: i32 = 16;
pub const xlretFailed: i32 = 32;
pub const xlretUncalced: i32 = 64;
pub const xlretNotThreadSafe: i32 = 128;
pub const xlretInvAsynchronousContext: i32 = 256;
pub const xlretNotClusterSafe: i32 = 512;

// Bits combined into function numbers.
pub const xlCommand: i32 = 0x8000;
pub const xlSpecial: i32 = 0x4000;
pub const xlIntl: i32 = 0x2000;
pub const xlPrompt: i32 = 0x1000;

// C-API-only functions.
pub const xlFree: i32 = xlSpecial;
pub const xlCoerce: i32 = 2 | xlSpecial;
pub const xlSheetId: i32 = 4 | xlSpecial;
pub const xlSheetNm: i32 = 5 | xlSpecial;
pub const xlAbort: i32 = 6 | xlSpecial;
pub const xlGetName: i32 = 9 | xlSpecial;
pub const xlAsyncReturn: i32 = 16 | xlSpecial;
pub const xlEventRegister: i32 = 17 | xlSpecial;

// Events for xlEventRegister.
pub const xleventCalculationEnded: i32 = 1;
pub const xleventCalculationCanceled: i32 = 2;

// Worksheet and macro functions.
pub const xlfSetName: i32 = 88;
pub const xlfCaller: i32 = 89;
pub const xlfRegister: i32 = 149;
pub const xlfUnregister: i32 = 201;
pub const xlfRtd: i32 = 379;
