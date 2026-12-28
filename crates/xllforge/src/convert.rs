//! Conversions between Rust types and worksheet values.

use crate::raw::{XlCells, XlRef, XlView};
use crate::registry::AbiType;
use crate::{XlArray, XlError, XlFailure, XlMatrix, XlValue};

/// A type that can be read from a worksheet argument.
///
/// Scalars accept a 1x1 range as its only cell, read an empty cell as zero or
/// `""`, and pass an error in the cell on. Text is never parsed as a number:
/// that depends on the user's locale, which Excel only applies to arguments
/// registered as `B`.
pub trait FromXl: Sized {
    /// How an argument of this type is registered.
    const ABI: AbiType = AbiType::Oper;

    fn from_xl(x: XlRef<'_>) -> Result<Self, XlError>;
}

/// A type that can be returned to a worksheet.
pub trait IntoXl {
    /// How a function that cannot fail registers this return type.
    const ABI: AbiType = AbiType::Oper;

    fn into_xl(self) -> XlValue;

    /// Like [`into_xl`](Self::into_xl), but keeps the message of a failure. An error
    /// value counts as a failure without a message.
    fn into_result(self) -> Result<XlValue, XlFailure>
    where
        Self: Sized,
    {
        match self.into_xl() {
            XlValue::Err(error) => Err(error.into()),
            value => Ok(value),
        }
    }
}

pub(crate) fn number(view: XlView<'_>) -> Result<f64, XlError> {
    match view {
        XlView::Num(n) => Ok(n),
        XlView::Int(i) => Ok(f64::from(i)),
        XlView::Bool(b) => Ok(f64::from(u8::from(b))),
        XlView::Nil => Ok(0.0),
        XlView::Err(e) => Err(e),
        XlView::Str(_) | XlView::Missing | XlView::Multi(_) => Err(XlError::Value),
    }
}

/// Reads an array argument; a single cell counts as a 1x1 array.
fn numbers(x: XlRef<'_>) -> Result<(Vec<f64>, usize), XlError> {
    match x.view() {
        XlView::Multi(cells) => {
            let values = XlCells::iter(cells)
                .map(|c| number(c.view()))
                .collect::<Result<_, _>>()?;
            Ok((values, cells.cols()))
        }
        view => Ok((vec![number(view)?], 1)),
    }
}

impl FromXl for f64 {
    const ABI: AbiType = AbiType::Number;

    fn from_xl(x: XlRef<'_>) -> Result<Self, XlError> {
        number(x.scalar_view())
    }
}

impl FromXl for bool {
    fn from_xl(x: XlRef<'_>) -> Result<Self, XlError> {
        number(x.scalar_view()).map(|n| n != 0.0)
    }
}

/// Fractions are cut off, as in Excel's own integer arguments.
impl FromXl for i32 {
    fn from_xl(x: XlRef<'_>) -> Result<Self, XlError> {
        let n = number(x.scalar_view())?.trunc();
        if (f64::from(i32::MIN)..=f64::from(i32::MAX)).contains(&n) {
            Ok(n as i32)
        } else {
            Err(XlError::Num)
        }
    }
}

/// Numbers use Rust's formatting, not the cell's number format.
impl FromXl for String {
    fn from_xl(x: XlRef<'_>) -> Result<Self, XlError> {
        match x.scalar_view() {
            XlView::Str(units) => Ok(String::from_utf16_lossy(units)),
            XlView::Num(n) => Ok(n.to_string()),
            XlView::Int(i) => Ok(i.to_string()),
            XlView::Bool(b) => Ok(if b { "TRUE" } else { "FALSE" }.into()),
            XlView::Nil => Ok(String::new()),
            XlView::Err(e) => Err(e),
            XlView::Missing | XlView::Multi(_) => Err(XlError::Value),
        }
    }
}

/// A missing argument or an empty cell is `None`.
impl<T: FromXl> FromXl for Option<T> {
    fn from_xl(x: XlRef<'_>) -> Result<Self, XlError> {
        match x.scalar_view() {
            XlView::Missing | XlView::Nil => Ok(None),
            _ => T::from_xl(x).map(Some),
        }
    }
}

/// All cells, row by row.
impl FromXl for Vec<f64> {
    fn from_xl(x: XlRef<'_>) -> Result<Self, XlError> {
        numbers(x).map(|(values, _)| values)
    }
}

/// One inner vector per row.
impl FromXl for Vec<Vec<f64>> {
    fn from_xl(x: XlRef<'_>) -> Result<Self, XlError> {
        let (values, cols) = numbers(x)?;
        Ok(values.chunks(cols.max(1)).map(<[f64]>::to_vec).collect())
    }
}

/// Reads cells like `f64`. A function that takes only numbers and matrices
/// receives a block from Excel instead, which converts the cells itself.
impl FromXl for XlMatrix {
    const ABI: AbiType = AbiType::Matrix;

    fn from_xl(x: XlRef<'_>) -> Result<Self, XlError> {
        let (values, cols) = numbers(x)?;
        Self::new(values.len() / cols.max(1), cols, values)
    }
}

impl FromXl for XlValue {
    fn from_xl(x: XlRef<'_>) -> Result<Self, XlError> {
        Ok(x.to_value())
    }
}

/// A single cell counts as a 1x1 array.
impl FromXl for XlArray {
    fn from_xl(x: XlRef<'_>) -> Result<Self, XlError> {
        match x.to_value() {
            XlValue::Multi(array) => Ok(array),
            XlValue::Missing => Err(XlError::Value),
            value => Ok(Self::row(vec![value])),
        }
    }
}

/// Hands a conversion error to the function instead of returning it to Excel.
impl<T: FromXl> FromXl for Result<T, XlError> {
    fn from_xl(x: XlRef<'_>) -> Result<Self, XlError> {
        Ok(T::from_xl(x))
    }
}

impl IntoXl for f64 {
    const ABI: AbiType = AbiType::Number;

    fn into_xl(self) -> XlValue {
        XlValue::Num(self)
    }
}

impl IntoXl for bool {
    fn into_xl(self) -> XlValue {
        XlValue::Bool(self)
    }
}

impl IntoXl for i32 {
    fn into_xl(self) -> XlValue {
        XlValue::Int(self)
    }
}

impl IntoXl for String {
    fn into_xl(self) -> XlValue {
        XlValue::Str(self)
    }
}

impl IntoXl for &str {
    fn into_xl(self) -> XlValue {
        XlValue::Str(self.into())
    }
}

/// `None` is an empty value, which Excel shows as 0.
impl<T: IntoXl> IntoXl for Option<T> {
    fn into_xl(self) -> XlValue {
        self.map_or(XlValue::Nil, T::into_xl)
    }

    fn into_result(self) -> Result<XlValue, XlFailure> {
        self.map_or(Ok(XlValue::Nil), T::into_result)
    }
}

/// A single column.
impl IntoXl for Vec<f64> {
    fn into_xl(self) -> XlValue {
        XlArray::column(self.into_iter().map(XlValue::Num).collect()).into_xl()
    }
}

/// One inner vector per row; short rows are filled up with `#N/A`.
impl IntoXl for Vec<Vec<f64>> {
    fn into_xl(self) -> XlValue {
        let rows = self.len();
        let cols = self.iter().map(Vec::len).max().unwrap_or(0);
        let mut cells = Vec::with_capacity(rows * cols);
        for (i, row) in self.into_iter().enumerate() {
            cells.extend(row.into_iter().map(XlValue::Num));
            cells.resize((i + 1) * cols, XlValue::Err(XlError::NA));
        }
        XlArray::new(rows, cols, cells).into_xl()
    }
}

impl IntoXl for XlMatrix {
    const ABI: AbiType = AbiType::Matrix;

    fn into_xl(self) -> XlValue {
        let (rows, cols) = (self.rows(), self.cols());
        let cells = self.into_values().into_iter().map(XlValue::Num).collect();
        XlArray::new(rows, cols, cells).into_xl()
    }
}

impl IntoXl for XlValue {
    fn into_xl(self) -> XlValue {
        self
    }
}

impl IntoXl for XlArray {
    fn into_xl(self) -> XlValue {
        XlValue::Multi(self)
    }
}

impl IntoXl for XlError {
    fn into_xl(self) -> XlValue {
        XlValue::Err(self)
    }
}

/// Works with [`XlError`], [`XlFailure`] and every type that converts into the latter.
impl<T: IntoXl, E: Into<XlFailure>> IntoXl for Result<T, E> {
    fn into_xl(self) -> XlValue {
        self.map_or_else(|e| XlValue::Err(e.into().error()), T::into_xl)
    }

    fn into_result(self) -> Result<XlValue, XlFailure> {
        self.map_err(Into::into)?.into_result()
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::raw::OwnedOper;

    fn read<T: FromXl>(value: XlValue) -> Result<T, XlError> {
        T::from_xl(OwnedOper::new(&value).borrow())
    }

    fn grid() -> XlValue {
        vec![vec![1.0, 2.0], vec![3.0, 4.0]].into_xl()
    }

    #[test]
    fn listed_types_round_trip() {
        assert_eq!(read(1.5.into_xl()), Ok(1.5));
        assert_eq!(read(true.into_xl()), Ok(true));
        assert_eq!(read((-7).into_xl()), Ok(-7));
        assert_eq!(read("héllo 😀".into_xl()), Ok("héllo 😀".to_string()));
        assert_eq!(read(Some(2.0).into_xl()), Ok(Some(2.0)));
        assert_eq!(read(None::<f64>.into_xl()), Ok(None::<f64>));
        assert_eq!(read(vec![1.0, 2.0].into_xl()), Ok(vec![1.0, 2.0]));
        assert_eq!(read(grid()), Ok(vec![vec![1.0, 2.0], vec![3.0, 4.0]]));
        assert_eq!(read(grid()), Ok(grid()));
        let matrix = XlMatrix::new(2, 2, vec![1.0, 2.0, 3.0, 4.0]).unwrap();
        assert_eq!(read(grid()), Ok(matrix.clone()));
        assert_eq!(matrix.into_xl(), grid());
        let failed: Result<f64, _> = Err(XlError::Num);
        assert_eq!(read(failed.into_xl()), Ok(failed));
    }

    #[test]
    fn scalar_coercions() {
        assert_eq!(read(XlValue::Int(3)), Ok(3.0));
        assert_eq!(read(XlValue::Bool(true)), Ok(1.0));
        assert_eq!(read(XlValue::Nil), Ok(0.0));
        assert_eq!(read(XlValue::Num(-2.9)), Ok(-2));
        assert_eq!(read(XlValue::Num(3.0)), Ok("3".to_string()));
        assert_eq!(read(vec![5.0].into_xl()), Ok(5.0));
        assert_eq!(read::<f64>("3".into_xl()), Err(XlError::Value));
        assert_eq!(read::<f64>(XlValue::Missing), Err(XlError::Value));
        assert_eq!(read::<f64>(grid()), Err(XlError::Value));
        assert_eq!(read::<i32>(XlValue::Num(3e9)), Err(XlError::Num));
        assert_eq!(read::<i32>(XlValue::Num(f64::NAN)), Err(XlError::Num));
    }

    #[test]
    fn matrix_cells_are_read_like_numbers() {
        let one = |value| XlMatrix::filled(1, 1, value);
        assert_eq!(read(XlValue::Num(5.0)), one(5.0));
        assert_eq!(read(XlValue::Nil), one(0.0));
        assert_eq!(read::<XlMatrix>("5".into_xl()), Err(XlError::Value));
        assert_eq!(read::<XlMatrix>(XlValue::Missing), Err(XlError::Value));
        let mixed = |cell| XlArray::row(vec![XlValue::Bool(true), cell]).into_xl();
        assert_eq!(
            read(mixed(XlValue::Nil)),
            XlMatrix::new(1, 2, vec![1.0, 0.0])
        );
        let error = mixed(XlValue::Err(XlError::NA));
        assert_eq!(read::<XlMatrix>(error), Err(XlError::NA));
        assert_eq!(read::<XlMatrix>(mixed("x".into_xl())), Err(XlError::Value));
    }

    #[test]
    fn missing_and_empty_are_none() {
        assert_eq!(read(XlValue::Missing), Ok(None::<String>));
        assert_eq!(
            read(XlArray::row(vec![XlValue::Nil]).into_xl()),
            Ok(None::<f64>)
        );
        assert_eq!(read(XlValue::Num(1.0)), Ok(Some(1.0)));
    }

    #[test]
    fn errors_propagate_from_scalars_and_cells() {
        let error = XlValue::Err(XlError::NA);
        assert_eq!(read::<f64>(error.clone()), Err(XlError::NA));
        assert_eq!(read::<Option<f64>>(error.clone()), Err(XlError::NA));
        let mixed = XlArray::row(vec![XlValue::Num(1.0), error]).into_xl();
        assert_eq!(read::<Vec<f64>>(mixed), Err(XlError::NA));
    }

    #[test]
    fn ragged_rows_are_padded() {
        let XlValue::Multi(array) = vec![vec![1.0], vec![2.0, 3.0]].into_xl() else {
            panic!("expected an array");
        };
        assert_eq!((array.rows(), array.cols()), (2, 2));
        assert_eq!(array.get(0, 1), Some(&XlValue::Err(XlError::NA)));
        assert_eq!(array.get(1, 0), Some(&XlValue::Num(2.0)));
    }

    #[test]
    fn error_codes_map_both_ways() {
        use XlError::*;
        for error in [Null, Div0, Value, Ref, Name, Num, NA, GettingData] {
            assert_eq!(XlError::from_code(error.code()), error);
        }
        assert_eq!(XlError::from_code(9999), Value);
    }
}
