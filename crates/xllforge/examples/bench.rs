//! The same calculations through every way of passing numbers. Used by
//! tests/excel-perf/run.ps1; docs/PERF.md has the results.

#![forbid(unsafe_code)]

use xllforge::{xl_fn, XlError, XlMatrix};

fn calculate(x: f64, k: f64) -> f64 {
    x * k + 1.0
}

/// `B`, one call per cell.
#[xl_fn(name = "BENCH.SCALAR", thread_safe)]
fn scalar(x: f64, k: f64) -> f64 {
    calculate(x, k)
}

/// `Q`, one call per cell.
#[xl_fn(name = "BENCH.SCALARQ", thread_safe)]
fn scalar_q(x: f64, k: f64) -> Result<f64, XlError> {
    Ok(calculate(x, k))
}

/// `Q`, one call.
#[xl_fn(name = "BENCH.BROADCAST", thread_safe, broadcast)]
fn broadcast(x: f64, k: f64) -> f64 {
    calculate(x, k)
}

/// `Q`, one call.
#[xl_fn(name = "BENCH.VECVEC", thread_safe)]
fn vecvec(mut x: Vec<Vec<f64>>, k: f64) -> Vec<Vec<f64>> {
    x.iter_mut().flatten().for_each(|x| *x = calculate(*x, k));
    x
}

/// `K%`, one call.
#[xl_fn(name = "BENCH.MATRIX", thread_safe)]
fn matrix(x: XlMatrix, k: f64) -> XlMatrix {
    x.map(|x| calculate(x, k))
}

/// `Q` argument, one number back.
#[xl_fn(name = "BENCH.VECVECSUM", thread_safe)]
fn vecvec_sum(x: Vec<Vec<f64>>) -> f64 {
    x.iter().flatten().sum()
}

/// `K%` argument, one number back.
#[xl_fn(name = "BENCH.MATRIXSUM", thread_safe)]
fn matrix_sum(x: XlMatrix) -> f64 {
    x.values().iter().sum()
}

xllforge::addin! {
    name: "xllforge benchmark",
    functions: [scalar, scalar_q, broadcast, vecvec, matrix, vecvec_sum, matrix_sum],
}
