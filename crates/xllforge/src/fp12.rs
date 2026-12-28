//! Boundary module: `FP12` blocks, the memory behind type `K%`.
//!
//! Excel never gives an `FP12` result back: `xlAutoFree12` is not called for it.
//! Each thread therefore keeps its last result and overwrites it with the next.
//! That is sound because Excel copies a result before it calls anything else on
//! the same thread, and passes arguments in its own memory. Both were measured;
//! see docs/ABI-NOTES.md.

use std::cell::RefCell;
use std::ptr;

use xllforge_sys::FP12;

use crate::matrix::{cell_count, reserve};
use crate::{XlError, XlMatrix};

/// Bytes before the first cell.
const HEADER: usize = std::mem::offset_of!(FP12, array);
const _: () = assert!(HEADER == size_of::<f64>());

/// A thread's buffer up to this many doubles (1 MiB) is never given back.
const KEEP: usize = 128 * 1024;

thread_local! {
    /// The last result returned on this thread: the header in the space of one
    /// double, then the cells. Freed when the thread ends.
    static RESULT: RefCell<Vec<f64>> = const { RefCell::new(Vec::new()) };
}

/// Copies an argument.
///
/// # Safety
///
/// `fp` must be null or point to a valid block (any alignment).
pub(crate) unsafe fn read(fp: *const FP12) -> Result<XlMatrix, XlError> {
    if fp.is_null() {
        return Err(XlError::Value);
    }
    // SAFETY: the header is readable per the contract.
    let (rows, cols) = unsafe {
        (
            ptr::addr_of!((*fp).rows).read_unaligned(),
            ptr::addr_of!((*fp).columns).read_unaligned(),
        )
    };
    let (Ok(rows), Ok(cols)) = (usize::try_from(rows), usize::try_from(cols)) else {
        return Err(XlError::Value);
    };
    let len = cell_count(rows, cols)?;
    let mut values: Vec<f64> = reserve(len)?;
    // SAFETY: rows * cols doubles follow the header, `values` has room for them,
    // and copying bytes needs no alignment. Any bytes are a valid f64.
    unsafe {
        let source = fp.cast::<u8>().add(HEADER);
        let bytes = len * size_of::<f64>();
        ptr::copy_nonoverlapping(source, values.as_mut_ptr().cast::<u8>(), bytes);
        values.set_len(len);
    }
    XlMatrix::new(rows, cols, values)
}

/// Copies the result into this thread's buffer, which stays valid until the
/// next call of this function on the same thread. Null when memory runs out.
pub(crate) fn publish(matrix: &XlMatrix) -> *mut FP12 {
    let values = matrix.values();
    let len = 1 + values.len();
    // XlMatrix limits both to worksheet dimensions, which fit. The columns, in
    // the upper half, are too small for the bits to be a NaN.
    let mut header = [0; HEADER];
    header[..4].copy_from_slice(&(matrix.rows() as i32).to_ne_bytes());
    header[4..].copy_from_slice(&(matrix.cols() as i32).to_ne_bytes());
    RESULT
        .try_with(|buffer| {
            let mut buffer = buffer.borrow_mut();
            let wasteful = buffer.capacity() > KEEP && buffer.capacity() / 4 > len;
            if buffer.capacity() < len || wasteful {
                // Dropped first, so that both never exist at the same time.
                *buffer = Vec::new();
                match reserve(len) {
                    Ok(new) => *buffer = new,
                    Err(_) => return ptr::null_mut(),
                }
            }
            buffer.clear();
            buffer.push(f64::from_ne_bytes(header));
            buffer.extend_from_slice(values);
            buffer.as_mut_ptr().cast()
        })
        .unwrap_or(ptr::null_mut())
}

#[cfg(test)]
mod tests {
    use super::*;

    fn matrix(rows: usize, cols: usize) -> XlMatrix {
        XlMatrix::from_fn(rows, cols, |r, c| (r * cols + c) as f64).unwrap()
    }

    fn capacity() -> usize {
        RESULT.with_borrow(Vec::capacity)
    }

    #[test]
    fn blocks_round_trip() {
        for (rows, cols) in [(1, 1), (2, 3), (1000, 100), (1, crate::MAX_COLS)] {
            let matrix = matrix(rows, cols);
            // SAFETY: the block stays valid until the next `publish`.
            unsafe {
                let fp = publish(&matrix);
                assert_eq!(((*fp).rows, (*fp).columns), (rows as i32, cols as i32));
                assert_eq!(read(fp), Ok(matrix));
            }
        }
    }

    #[test]
    fn misaligned_blocks_are_readable() {
        let matrix = matrix(2, 2);
        let mut bytes = [0u8; 48];
        // SAFETY: the block has 40 bytes, which fit at offset 4.
        unsafe {
            let target = bytes.as_mut_ptr().add(4);
            ptr::copy_nonoverlapping(publish(&matrix).cast::<u8>(), target, 40);
            assert_eq!(read(target.cast()), Ok(matrix));
        }
    }

    #[test]
    fn invalid_blocks_are_errors() {
        // SAFETY: null is allowed, and invalid headers are not followed.
        unsafe {
            assert_eq!(read(ptr::null()), Err(XlError::Value));
            for (rows, columns) in [(0, 0), (-1, 1), (1, -1), (i32::MAX, 1)] {
                let array = [0.0];
                let fp = FP12 {
                    rows,
                    columns,
                    array,
                };
                assert_eq!(read(&fp), Err(XlError::Value));
            }
        }
    }

    #[test]
    fn buffer_is_reused_and_shrinks() {
        publish(&matrix(100, 10));
        assert_eq!(capacity(), 1001);
        publish(&matrix(10, 10));
        assert_eq!(capacity(), 1001);
        publish(&matrix(1000, 1000));
        publish(&matrix(500, 1000));
        assert_eq!(capacity(), 1_000_001);
        publish(&matrix(10, 10));
        assert_eq!(capacity(), 101);
    }

    #[test]
    fn threads_have_separate_buffers() {
        let first = publish(&matrix(2, 2));
        std::thread::spawn(|| publish(&XlMatrix::filled(2, 2, 9.0).unwrap()) as usize)
            .join()
            .unwrap();
        // SAFETY: this thread has not published anything since.
        assert_eq!(unsafe { read(first) }, Ok(matrix(2, 2)));
    }
}
