# Performance

How long Excel needs to put 100,000 numbers through a function, depending on how they
are passed. The function computes `x * k + 1`, so nearly all of the time is overhead.

## Results

Measured on 2026-12-29 with `tests/excel-perf/run.ps1`: Excel 2021 (16.0.20326) 64-bit,
Windows 11 VM with 8 virtual cores (Intel Core i5-13500), rustc 1.101.0, release build.
Manual calculation mode, screen updating off, 8 calculation threads or
multi-threaded calculation turned off. Range of 1000 x 100 cells, one full recalculation,
median of 25 runs in milliseconds:

| Path | Calls | 8 threads | 1 thread |
|---|---|---|---|
| (1) Scalar function filled down, `f64` result (`B`) | 100,000 | 28.7 | 84.5 |
| (1) Scalar function filled down, `Result<f64, XlError>` (`Q`) | 100,000 | 241 | 367 |
| (2) `#[xl_fn(broadcast)]` (`Q`) | 1 | 5.65 | 5.38 |
| (3) `Vec<Vec<f64>>` in and out (`Q`) | 1 | 8.45 | 8.09 |
| (4) `XlMatrix` in and out (`K%`) | 1 | 3.32 | 3.09 |
| Excel's own `=A1*2+1` filled down | none | 3.30 | 3.72 |
| Excel's own `=A1:CV1000*2+1` | none | 4.63 | 4.52 |

The same range reduced to one number:

| Path | 8 threads | 1 thread |
|---|---|---|
| `Vec<Vec<f64>>` (`Q`) | 2.65 | 2.66 |
| `XlMatrix` (`K%`) | 0.82 | 0.65 |
| Excel's own `SUM` | 0.42 | 0.39 |

An empty workbook takes less than 0.1 ms. In a second run the medians differed by up to
10%, and by 19% for Excel's array formula on one thread. A single column of 100,000
cells gives the same order, with 4.3 ms for (4), 6.4 for (2), 12.6 for (3), 29 and 243
for (1) on 8 threads.

## What follows

- **`XlMatrix` is the fastest path**: 2.5 times as fast as `Vec<Vec<f64>>` in and out, and 3
  times when only the argument is large.
- **One `broadcast` call beats filling down** by 5 times against `B` and 43 times against
  `Q` on 8 threads. It is slower than `XlMatrix`, which is the price of keeping
  errors per cell.
- **Filling down a `Q` function is slow**: 8 times slower than `B` on 8 threads. For a
  function used in very many cells, a plain `f64` result or `broadcast` matters.
- **None of this beats Excel's own arithmetic.** A simple formula filled down is as fast as
  the best path here. An add-in pays off for calculations Excel does not have.
- **A slow function can be faster filled down**, because Excel spreads the cells over its
  threads, while one call uses one thread. From the numbers above, the break-even is
  a function that takes roughly 0.3 microseconds per cell on 8 threads. This is an
  estimate that assumes perfect scaling, not a measurement.

Only 64-bit Excel was measured.

## Reproduce

```powershell
cargo build --release -p xllforge --example bench --target x86_64-pc-windows-msvc
powershell -NoProfile -ExecutionPolicy Bypass -File tests\excel-perf\run.ps1
```

`-Rows`, `-Columns` and `-Runs` change the size. The functions are in
[bench.rs](../crates/xllforge/examples/bench.rs). The script checks the sum of every result
against Excel's own.
