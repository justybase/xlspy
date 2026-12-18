---
description: "xlspy performance highlights: XLSB and XLSX read/write speed, the native Rust extension, and how to measure your own workload."
---

# Performance

**2.5 million cells in under a second, as XLSB.** The native Rust extension
accelerates XLSB read and write, the XLSX read and write paths, column widths and
`load_workbook()`.

## Headline numbers

50,000 × 50 cells (2.5 million cells), medians of three runs. The Windows row is
from the xlspy 1.4.0 development tree on Python 3.14.2 (2026-12-16), and
xlspy 1.5.0 keeps those core streaming paths unchanged while adding the pandas
engine and streaming options; the macOS row is a historical xlspy 0.14.0
measurement on Python 3.14.10 (2026-11-05):

| Machine | xlspy XLSB | xlspy XLSX | xlsxwriter | openpyxl |
| :--- | ---: | ---: | ---: | ---: |
| Windows 11, Ryzen 7 7840HS, Python 3.14.2 — write | **0.97 s** | **1.39 s** | 10.30 s | 17.34 s |
| Windows 11, Ryzen 7 7840HS, Python 3.14.2 — read | **0.15 s** | **0.54 s** | — | 11.27 s |
| macOS 27.2, Apple M4, Python 3.14.10 — write | **0.44 s** | **0.71 s** | 5.98 s | 9.71 s |
| macOS 27.2, Apple M4, Python 3.14.10 — read | **0.07 s** | **0.44 s** | — | 6.72 s |

The native module writes XLSB with inline strings about 4× faster than the
pure-Python fallback and reads XLSB about 46× faster (Windows 1.4.0 run).
Cross-platform comparisons are indicative, not a controlled hardware benchmark.

## What is fast

| Path | Why |
| :--- | :--- |
| `write_sheet()` to XLSB | rows are encoded and written as they are produced |
| `write_sheet()` to XLSX | rows spool, then the sheet is assembled once |
| `ExcelReader.get_rows()` | streams values, creates no `Cell` objects |
| `load_workbook()` | keeps only a style index per cell; styles are built lazily |
| Column autofit | native glyph metrics, 0.03 µs per cell |

## What costs time

- Shared strings grow with the number of distinct strings. Use
  `use_shared_strings=False` for high-cardinality exports.
- Styled cells and per-cell `Style` objects cost more than plain rows, but each
  distinct style combination is resolved once.
- `autofit_rows=None` measures every row and adds about 30% to an XLSB write.
- Loading a workbook builds a model; `ExcelReader` is faster for values only.

## Large and unusual sheets

Both XLSX row scanners (native and Python) read plain rows at full speed and
hand a row they cannot reproduce exactly to ElementTree. When that stops being
rare, the rest of the worksheet part goes to ElementTree once instead of per
row. The switch changes speed, not values: the fallback is the same parser the
readers use for a whole part.

| Guardrail | Value | Effect |
| :--- | :--- | :--- |
| Fallback run | 32 rows | after 32 rows in a row need ElementTree, the rest of the part does too |
| Fallback share | 25% of at least 512 rows | the same switch in `ExcelReader` when fallbacks alternate with plain rows |
| Pending row | 64 MiB | a row that never closes raises `InvalidFileError` |
| Columns | 16,384 (`XFD`) | a cell past the last column goes to ElementTree, which rejects it |
| Rows | 1,048,576 | `load_workbook` leaves a row outside the range to ElementTree |

`ExcelReader` sees every row, so it applies both the run and the share.
`load_workbook()` sees only the rows the native scanner leaves (formulas with
`data_only=False`, row attributes and unusual markup), so it uses a longer run
of 128: a block of formula rows near the top is not unusual, and the sheet below
it may still be plain rows the native scanner reads quickly. A workbook whose
first rows all have formulas therefore switches once, near row 128, rather than
building a tiny XML document for every row.

## Measure your own workload

```bash
python benchmarks/bench_io.py --out before.json
python benchmarks/bench_io.py --compare before.json --max-slowdown 1.03
```

The release gate runs the same benchmark cases in both backends and checks
native dispatch, time, memory and fallback rates:

```bash
python benchmarks/bench_gate.py --rows 100000 --cols 5 --repeat 3
# Record a baseline on a representative runner, then compare later runs:
python benchmarks/bench_gate.py --write-baseline build/bench-baseline.json
python benchmarks/bench_gate.py --baseline build/bench-baseline.json
```

The default gate covers streaming XLSX/XLSB writes (shared, inline and
autofit), `ExcelReader` reads, model loads, save of loaded styled workbooks,
updater replacement, DataFrame export and pivot editing. Memory is measured as
the peak resident-set delta of each child process. `XLSPY_BENCH_RUNNER` names
the baseline class (default `<OS>-<arch>`); the shape (rows, columns, repeats)
is recorded with the baseline and must match. The nightly workflow records
per-runner baselines on Ubuntu and Windows.

The full methodology, hardware and raw results are in
[Benchmarks](benchmarks.md). To disable the native module:

```bash
XLSPY_ACCEL=python python your_script.py
```
