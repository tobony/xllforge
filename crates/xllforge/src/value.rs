//! Owned worksheet values.

use std::fmt;

use xllforge_sys as sys;

use crate::boundary::not_finite;
use crate::XlFailure;

/// Rows in an Excel worksheet.
pub const MAX_ROWS: usize = 1_048_576;
/// Columns in an Excel worksheet.
pub const MAX_COLS: usize = 16_384;

/// A worksheet error value.
#[derive(Clone, Copy, Debug, PartialEq, Eq, Hash)]
pub enum XlError {
    Null,
    Div0,
    Value,
    Ref,
    Name,
    Num,
    NA,
    GettingData,
}

impl XlError {
    /// Excel's numeric code.
    pub const fn code(self) -> i32 {
        match self {
            Self::Null => sys::xlerrNull,
            Self::Div0 => sys::xlerrDiv0,
            Self::Value => sys::xlerrValue,
            Self::Ref => sys::xlerrRef,
            Self::Name => sys::xlerrName,
            Self::Num => sys::xlerrNum,
            Self::NA => sys::xlerrNA,
            Self::GettingData => sys::xlerrGettingData,
        }
    }

    /// Codes this library does not know become `#VALUE!`.
    pub const fn from_code(code: i32) -> Self {
        match code {
            sys::xlerrNull => Self::Null,
            sys::xlerrDiv0 => Self::Div0,
            sys::xlerrRef => Self::Ref,
            sys::xlerrName => Self::Name,
            sys::xlerrNum => Self::Num,
            sys::xlerrNA => Self::NA,
            sys::xlerrGettingData => Self::GettingData,
            _ => Self::Value,
        }
    }
}

impl fmt::Display for XlError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        f.write_str(match self {
            Self::Null => "#NULL!",
            Self::Div0 => "#DIV/0!",
            Self::Value => "#VALUE!",
            Self::Ref => "#REF!",
            Self::Name => "#NAME?",
            Self::Num => "#NUM!",
            Self::NA => "#N/A",
            Self::GettingData => "#GETTING_DATA",
        })
    }
}

impl std::error::Error for XlError {}

/// An owned worksheet value.
#[derive(Clone, Debug, PartialEq)]
pub enum XlValue {
    Num(f64),
    Str(String),
    Bool(bool),
    Err(XlError),
    Int(i32),
    /// The caller omitted the argument.
    Missing,
    /// An empty cell.
    Nil,
    Multi(XlArray),
}

/// A rectangular array in row-major order.
#[derive(Clone, Debug, PartialEq)]
pub struct XlArray {
    rows: usize,
    cols: usize,
    cells: Vec<XlValue>,
}

impl XlArray {
    /// Fails with `#VALUE!` unless `cells.len() == rows * cols`.
    pub fn new(rows: usize, cols: usize, cells: Vec<XlValue>) -> Result<Self, XlError> {
        if rows.checked_mul(cols) == Some(cells.len()) {
            Ok(Self { rows, cols, cells })
        } else {
            Err(XlError::Value)
        }
    }

    /// A single column.
    pub fn column(cells: Vec<XlValue>) -> Self {
        Self {
            rows: cells.len(),
            cols: 1,
            cells,
        }
    }

    /// A single row.
    pub fn row(cells: Vec<XlValue>) -> Self {
        Self {
            rows: 1,
            cols: cells.len(),
            cells,
        }
    }

    pub fn rows(&self) -> usize {
        self.rows
    }

    pub fn cols(&self) -> usize {
        self.cols
    }

    pub fn get(&self, row: usize, col: usize) -> Option<&XlValue> {
        if row < self.rows && col < self.cols {
            self.cells.get(row * self.cols + col)
        } else {
            None
        }
    }

    /// All cells, row by row.
    pub fn cells(&self) -> &[XlValue] {
        &self.cells
    }

    pub fn into_cells(self) -> Vec<XlValue> {
        self.cells
    }
}

impl XlValue {
    /// Why [`into_returnable`](Self::into_returnable) replaces the value as a whole.
    pub(crate) fn unreturnable(&self) -> Option<XlFailure> {
        match self {
            Self::Num(n) if !n.is_finite() => Some(not_finite(*n)),
            Self::Multi(XlArray { rows, cols, .. })
                if !(1..=MAX_ROWS).contains(rows) || !(1..=MAX_COLS).contains(cols) =>
            {
                let message =
                    format!("the result has {rows}x{cols} cells, which a worksheet cannot hold");
                Some(XlFailure::new(XlError::Value, message))
            }
            _ => None,
        }
    }

    /// Replaces what Excel cannot represent as a function result: non-finite
    /// numbers become `#NUM!`; empty, oversized and nested arrays `#VALUE!`.
    pub(crate) fn into_returnable(self) -> Self {
        match self {
            Self::Num(n) if !n.is_finite() => Self::Err(XlError::Num),
            Self::Multi(mut array) => {
                if !(1..=MAX_ROWS).contains(&array.rows) || !(1..=MAX_COLS).contains(&array.cols) {
                    return Self::Err(XlError::Value);
                }
                for cell in &mut array.cells {
                    match cell {
                        Self::Num(n) if !n.is_finite() => *cell = Self::Err(XlError::Num),
                        Self::Multi(_) => *cell = Self::Err(XlError::Value),
                        _ => {}
                    }
                }
                Self::Multi(array)
            }
            other => other,
        }
    }
}
