//! The dense numeric matrix.

use std::ops::{Index, IndexMut};

use crate::{XlError, MAX_COLS, MAX_ROWS};

/// A block of numbers in row-major order, with at least one and at most a
/// worksheet full of cells.
///
/// In a function whose other parameters and result are `f64` or `XlMatrix`, it
/// crosses the boundary as one block (`FP12`, type code `K%`) instead of one
/// `XLOPER12` per cell. A NaN or infinite cell of a result shows as `#NUM!`.
///
/// ```
/// use xllforge::XlMatrix;
///
/// let m = XlMatrix::new(2, 3, vec![1.0, 2.0, 3.0, 4.0, 5.0, 6.0])?;
/// assert_eq!(m[(1, 0)], 4.0);
/// assert_eq!(m.iter_rows().map(|row| row.iter().sum::<f64>()).collect::<Vec<_>>(), [6.0, 15.0]);
/// assert_eq!(m.map(|x| x * 2.0).values()[5], 12.0);
/// # Ok::<(), xllforge::XlError>(())
/// ```
#[derive(Clone, Debug, PartialEq)]
pub struct XlMatrix {
    rows: usize,
    cols: usize,
    values: Vec<f64>,
}

/// Number of cells, or `#VALUE!` for dimensions that no worksheet range has.
/// Excel crashes on some of these when it receives them in an `FP12`.
pub(crate) fn cell_count(rows: usize, cols: usize) -> Result<usize, XlError> {
    if (1..=MAX_ROWS).contains(&rows) && (1..=MAX_COLS).contains(&cols) {
        rows.checked_mul(cols).ok_or(XlError::Value)
    } else {
        Err(XlError::Value)
    }
}

/// An empty vector with room for `len` elements, or `#NUM!` when there is not
/// enough memory, which would otherwise end the Excel process.
pub(crate) fn reserve<T>(len: usize) -> Result<Vec<T>, XlError> {
    let mut vec = Vec::new();
    vec.try_reserve_exact(len).map_err(|_| XlError::Num)?;
    Ok(vec)
}

impl XlMatrix {
    /// Fails with `#VALUE!` unless `values.len() == rows * cols` and the
    /// dimensions are between 1 and [`MAX_ROWS`] or [`MAX_COLS`].
    pub fn new(rows: usize, cols: usize, values: Vec<f64>) -> Result<Self, XlError> {
        if cell_count(rows, cols)? == values.len() {
            Ok(Self { rows, cols, values })
        } else {
            Err(XlError::Value)
        }
    }

    /// Every cell is `value`. Fails with `#VALUE!` for invalid dimensions and
    /// with `#NUM!` when there is not enough memory.
    pub fn filled(rows: usize, cols: usize, value: f64) -> Result<Self, XlError> {
        let len = cell_count(rows, cols)?;
        let mut values = reserve(len)?;
        values.resize(len, value);
        Ok(Self { rows, cols, values })
    }

    /// Calls `f(row, col)` for every cell, row by row. Fails like [`filled`](Self::filled).
    pub fn from_fn(
        rows: usize,
        cols: usize,
        mut f: impl FnMut(usize, usize) -> f64,
    ) -> Result<Self, XlError> {
        let mut values = reserve(cell_count(rows, cols)?)?;
        for row in 0..rows {
            values.extend((0..cols).map(|col| f(row, col)));
        }
        Ok(Self { rows, cols, values })
    }

    pub fn rows(&self) -> usize {
        self.rows
    }

    pub fn cols(&self) -> usize {
        self.cols
    }

    pub fn get(&self, row: usize, col: usize) -> Option<f64> {
        (row < self.rows && col < self.cols).then(|| self.values[row * self.cols + col])
    }

    /// All cells, row by row.
    pub fn values(&self) -> &[f64] {
        &self.values
    }

    pub fn values_mut(&mut self) -> &mut [f64] {
        &mut self.values
    }

    pub fn into_values(self) -> Vec<f64> {
        self.values
    }

    /// One slice per row.
    pub fn iter_rows(&self) -> std::slice::ChunksExact<'_, f64> {
        self.values.chunks_exact(self.cols)
    }

    /// Applies `f` to every cell, reusing the memory.
    pub fn map(mut self, mut f: impl FnMut(f64) -> f64) -> Self {
        for value in &mut self.values {
            *value = f(*value);
        }
        self
    }
}

/// `matrix[(row, col)]`, zero-based. Panics outside the matrix.
impl Index<(usize, usize)> for XlMatrix {
    type Output = f64;

    fn index(&self, (row, col): (usize, usize)) -> &f64 {
        assert!(col < self.cols, "column {col} of {}", self.cols);
        &self.values[row * self.cols + col]
    }
}

impl IndexMut<(usize, usize)> for XlMatrix {
    fn index_mut(&mut self, (row, col): (usize, usize)) -> &mut f64 {
        assert!(col < self.cols, "column {col} of {}", self.cols);
        &mut self.values[row * self.cols + col]
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn dimensions_are_checked() {
        assert!(XlMatrix::new(2, 2, vec![0.0; 4]).is_ok());
        assert!(XlMatrix::filled(MAX_ROWS, 1, 0.0).is_ok());
        assert!(XlMatrix::filled(1, MAX_COLS, 0.0).is_ok());
        for (rows, cols, len) in [
            (2, 2, 3),
            (0, 0, 0),
            (0, 3, 0),
            (3, 0, 0),
            (MAX_ROWS + 1, 1, MAX_ROWS + 1),
            (1, MAX_COLS + 1, MAX_COLS + 1),
            (usize::MAX, 2, 0),
        ] {
            let values = vec![0.0; len];
            assert_eq!(XlMatrix::new(rows, cols, values), Err(XlError::Value));
        }
        assert_eq!(XlMatrix::filled(0, 1, 0.0), Err(XlError::Value));
        assert_eq!(XlMatrix::from_fn(1, 0, |_, _| 0.0), Err(XlError::Value));
    }

    #[test]
    fn missing_memory_is_an_error() {
        assert_eq!(reserve::<f64>(usize::MAX / 8), Err(XlError::Num));
    }

    #[test]
    fn cells_are_row_major() {
        let mut m = XlMatrix::from_fn(2, 3, |r, c| (10 * r + c) as f64).unwrap();
        assert_eq!(m.values(), [0.0, 1.0, 2.0, 10.0, 11.0, 12.0]);
        assert_eq!(m.get(1, 2), Some(12.0));
        assert_eq!((m.get(2, 0), m.get(0, 3)), (None, None));
        m[(1, 0)] = -1.0;
        assert_eq!(m.iter_rows().nth(1), Some(&[-1.0, 11.0, 12.0][..]));
        assert_eq!(m.map(|x| x + 1.0).into_values()[3], 0.0);
    }

    #[test]
    #[should_panic(expected = "column 3 of 3")]
    fn index_does_not_wrap_to_the_next_row() {
        let _ = XlMatrix::filled(2, 3, 0.0).unwrap()[(0, 3)];
    }
}
