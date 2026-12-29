# Roadmap

## Deferred

- **Branch protection on `main`.** Decided on 2026-12-29 to turn it on after
  about another month of development (end of January 2027 or later). Until
  then changes are pushed directly and CI runs on every push.
- **Real 32-bit Excel check.** Decided on 2026-12-29 to postpone. Until then
  the x86 build is covered in CI by the export check and the mock host, which
  exercise the stdcall thunks and memory ownership but are not Excel. Do this
  check before shipping an add-in to 32-bit Excel users. It needs a machine
  with 32-bit Office; `tests/excel-e2e/run.ps1` works unchanged.
- **Trusted code signing.** Needs a certificate. Packaging and signing are
  proven with a self-signed test certificate only.

## Planned features

Decided on 2026-12-29: implement in this order, one at a time. Mark each item
**Done** here when it is verified on Windows.

1. **Done (2026-12-29): `cargo xllforge` build tool and version resource.**
   See [TOOL.md](TOOL.md). Original plan: Today the `xtask`
   commands only work inside this repository, so other projects rename the DLL
   by hand. Ship them as an installable cargo subcommand (build both targets,
   name the `.xll`, check exports, package, sign) and embed product name,
   version and company in the file so Windows and signing services can read
   them.
2. **Done (2026-12-29): dense numeric arrays (`FP12`, type `K%`).** See
   [MACRO.md](MACRO.md#xlmatrix) and [PERF.md](PERF.md); verified in 64-bit Excel,
   x86 with the mock host only. Original plan: A numeric range currently
   arrives as one `XLOPER12` per cell. `FP12` passes a block of `f64` in one
   allocation. Add `XlMatrix` for parameters and returns, plus an opt-in way
   to apply a scalar function to a whole range in one call.
3. **Done (2026-12-29): error details.** See [ERRORS.md](ERRORS.md); verified in 64-bit
   Excel, x86 with the mock host only. Original plan: A failing function can only return `#VALUE!` or
   `#NUM!`. Let functions attach a message, keep the last messages per add-in,
   and expose them through a generated worksheet function and
   `OutputDebugString`.
4. **Done (2026-12-29): install helper.** See [INSTALL.md](INSTALL.md); verified in 64-bit
   Excel, the x86 package only as far as it is refused there. Original plan: Loading an XLL means browsing for it in the Add-ins
   dialog, and downloaded files are blocked. Add a small installer command
   that copies the file, clears the internet-zone mark on request, and
   registers it to load at Excel start, with a matching uninstall.
5. **Done (2026-12-29): argument help while typing.** See [INTELLISENSE.md](INTELLISENSE.md);
   verified in 64-bit Excel with Excel-DNA IntelliSense 1.9.0, for x86 only that the
   descriptions equal the registrations. Original plan: Registration already carries function and
   argument descriptions for the Function Wizard. Also generate the metadata
   file that the free Excel-DNA IntelliSense add-in reads, so tooltips appear
   in the cell. Confirm the file format before implementing.

6. **Done (2026-12-29): async worksheet functions.** See [ASYNC.md](ASYNC.md); verified in
   64-bit Excel, x86 with the mock host only. Excel keeps its calculation open until the
   results arrive, so this frees threads and allows interrupting, but users cannot work on
   during a long wait; item 7 can do that. Original plan: Run a slow function on a worker thread and
   deliver the result with `xlAsyncReturn`, so Excel stays responsive.
7. **Done (2026-12-29): RTD (real-time data).** See [RTD.md](RTD.md); verified in 64-bit Excel. For
   x86, a unit test calls the server through COM like Excel does; not verified in 32-bit Excel.
   Original plan: Push live updates into cells through Excel's RTD mechanism.

## Follow-ups

- **Done (2026-12-29): fast single `Q` results.** `Result<f64, _>` filled down is 8 times as fast on 8
  threads and 4 times on one. See [PERF.md](PERF.md); verified in 64-bit Excel, x86 with the mock host only.
- **Done (2026-12-29): reliable memory checks.** The error log does not leak; the test was wrong. See
  [TESTING.md](TESTING.md#memory-checks).
- **Open: the event "calculation ended".** With an asynchronous function in the add-in, Excel spends 2 ms and
  up to 26 KB more on every recalculation. See [ASYNC.md](ASYNC.md#memory).
- **Open: single texts** still need the slow call of `xlAutoFree12`. A buffer for each thread, like for
  `K%`, would avoid it.

## Out of scope

Ribbon and task panes, object handles. See [DESIGN.md](DESIGN.md).
