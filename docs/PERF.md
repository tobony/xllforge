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
| (1) Scalar function filled down, `f64` result (`B`) | 100,000 | 27.2 | 83.6 |
| (1) Scalar function filled down, `Result<f64, XlError>` (`Q`) | 100,000 | 30.2 | 93.3 |
| (2) `#[xl_fn(broadcast)]` (`Q`) | 1 | 5.80 | 5.75 |
| (3) `Vec<Vec<f64>>` in and out (`Q`) | 1 | 8.61 | 8.37 |
| (4) `XlMatrix` in and out (`K%`) | 1 | 3.29 | 3.21 |
| Excel's own `=A1*2+1` filled down | none | 3.00 | 3.69 |
| Excel's own `=A1:CV1000*2+1` | none | 5.32 | 4.54 |

The same range reduced to one number:

| Path | 8 threads | 1 thread |
|---|---|---|
| `Vec<Vec<f64>>` (`Q`) | 2.78 | 2.64 |
| `XlMatrix` (`K%`) | 0.82 | 0.71 |
| Excel's own `SUM` | 0.42 | 0.42 |

An empty workbook takes less than 0.1 ms. In a second run the medians differed by up to 13%.

## Where the time of a call for one cell goes

`Result<f64, _>` filled down used to take 8 times as long as `f64`. The probe
`tests/excel-probe/scalar.ps1` compares hand-written functions that differ in one thing each.
100,000 cells, median of 25 recalculations in milliseconds, all functions thread-safe:

| Function | 8 threads | 1 thread |
|---|---|---|
| `B` arguments, `B` result | 31.5 | 84.4 |
| ... with a panic guard | 31.5 | 83.5 |
| ... that also allocates and frees 32 bytes | 33.7 | 89.2 |
| `Q` arguments, `B` result | 31.1 | 90.8 |
| `Q` arguments, `Q` result, always the same constant | 33.8 | 88.9 |
| `B` arguments, `Q` result in memory of the thread | 30.8 | 85.7 |
| `Q` arguments, `Q` result in memory of the thread | 31.5 | 90.4 |
| ... with `xlbitDLLFree`, `B` arguments; `xlAutoFree12` does nothing | **249.6** | **361.2** |
| `Q` arguments, `Q` result on the heap, freed by `xlAutoFree12` | 249.4 | 373.1 |
| What `#[xl_fn]` generated before: the same with conversion, guard and log | 254.7 | 385.0 |
| What `#[xl_fn]` generates now | 32.7 | 94.0 |

- **The cause was Excel's call of `xlAutoFree12`**, even if that does nothing. It takes about 2.8
  microseconds on one thread, 3 times as long as the call of the function itself. With 8 threads
  the recalculation is only 1.5 times as fast, against 2.7 times without it, so the
  threads wait for each other inside Excel.
- **Everything else is small.** Passing values by pointer, conversion, allocation, the panic guard
  and the error log together add 5 to 10% on one thread, and less than the noise on 8. `B`
  for the arguments of a `Q` function gains nothing, so the macro does not mix them.
- **`Q` and `B` use the same threads**: all 8, with a similar share of the cells. Without
  `thread_safe` everything runs on the main thread, 96 to 100 ms.

Single numbers, booleans, errors and empty results are therefore returned in memory of the
calculation thread, without `xlbitDLLFree`. [ABI-NOTES.md](ABI-NOTES.md#single-q-results) says why
that is safe. The benchmark before and after, two runs each in turn:

| `Result<f64, XlError>` filled down | 8 threads | 1 thread |
|---|---|---|
| Before | 249, 248 | 379, 381 |
| After | 29.9, 30.2 | 93.7, 93.3 |
| `f64`, for comparison | 27.2 to 31.9 | 83.6 to 84.6 |

What remains is Excel's own: about 0.8 microseconds for each call on one thread.

**Failing calls cost more**, because the log asks Excel for the calling cell. 20,000 cells of
`XF.HEAD` on 8 threads take 6 ms if they succeed and 19 ms if all fail (before: 50 and 52).

## What follows

- **`XlMatrix` is the fastest path**: 2.5 times as fast as `Vec<Vec<f64>>` in and out, and 3
  times when only the argument is large.
- **One `broadcast` call beats filling down** by 5 times on 8 threads. It is slower than
  `XlMatrix`, which is the price of keeping errors per cell.
- **Return errors.** A function that returns `Result<f64, _>` can be filled down almost as fast as one
  that returns `f64`. There is no reason to return NaN instead.
- **Texts and arrays for each cell stay slow**, at least 2.5 ms for 1000 cells on 8 threads, because
  Excel must give their memory back. Return a number per cell and let a cell format or
  `TEXT` add the unit, or return one array for the whole table.
- **Mark functions `thread_safe`** if they are: this makes them 3 times as fast on 8 threads.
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
against Excel's own. For the costs of a single call:

```powershell
cargo build --release -p xllforge --example scalar_probe --target x86_64-pc-windows-msvc
powershell -NoProfile -ExecutionPolicy Bypass -File tests\excel-probe\scalar.ps1
```
