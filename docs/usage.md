---
description: "A task-oriented tour of the xlspy API: writing, styling, reading, updating and performance."
---

# Using xlspy

[Home](index.md) · [Runnable examples](https://github.com/justybase/xlspy/blob/main/examples/README.md) · [Benchmarks](benchmarks.md)

Read, write, and update Excel workbooks from Python. This guide covers the
APIs and options behind the [first workbook](learn/first-workbook.md).

The guide is split by task:

- [Writing workbooks](guide/writing.md): XlsbWriter and XlsxWriter: sheets, options, large exports, text rules, failures and errors.
- [Formatting and layout](guide/styling.md): Number and date formats, cell styles, column widths, sheet view, headers, conditional formats, tables and row/column groups.
- [Formulas, charts and other objects](guide/objects.md): Formulas, validation, hyperlinks, images, printing, charts, sparklines, slicers, shapes, rich text, document properties, pivot tables, comments and template metadata.
- [pandas and polars DataFrames](guide/dataframes.md): to_xlsx, to_xlsb, write_dataframe, read_dataframe and the optional pandas engine (`engine="xlspy"`).
- [Updating existing workbooks](guide/updating.md): XlsxUpdater, XlsmUpdater and XlsbUpdater.
- [Reading workbooks](guide/reading.md): ExcelReader and the read modes.
- [The workbook model](guide/model.md): load_workbook and Workbook: the openpyxl-like model, loaded XLSX and XLSB workbooks, read-only mode.

The [API reference](api/index.md) lists every public class and function with its arguments.

## Command line

Installing xlspy puts an `xlspy` command on the PATH; `python -m xlspy` works
without installing the script:

```bash
xlspy sheets report.xlsx
xlspy inspect report.xlsb --json
xlspy validate report.xlsx
xlspy validate report.xlsb --strict   # also fail on preserved-only/read-only features
xlspy convert report.xlsx report.xlsb
xlspy extract report.xlsx --sheet Sales --format csv --output sales.csv
xlspy extract report.xlsb --sheet Sales --format jsonl --limit 1000 > sales.jsonl
xlspy extract report.xlsx --all-sheets --format csv --output sheets/
xlspy replace report.xlsx --sheet Sales --from sales.csv --in-place
xlspy convert report.xlsx report.xlsb --values-only
xlspy diff before.xlsx after.xlsx --json
```

`inspect` shows sheet sizes and counts of tables, charts, images, notes and
conversations. `validate` parses every sheet and exits non-zero on a broken
file. `convert` rewrites through the workbook model, carrying the objects the
model supports between XLSX and XLSB.

`extract` streams one worksheet to CSV, JSON lines or a JSON array without
loading the workbook model, so it stays within bounded memory on large
sheets; `--sheet`/`--sheet-index` picks the sheet (required when a workbook
has several), `--formulas` writes formula text instead of cached values and
`--limit` caps the data rows. Output to a file is published atomically.
With `--all-sheets`, `--output` names a directory and each sheet becomes one
file in it. `replace` streams a CSV, JSONL or JSON file into one worksheet
of an existing workbook (the sheet's other data and the workbook's objects
stay), writing to `--output` or back to the file itself with `--in-place`;
text is preserved unless `--coerce` converts numbers, booleans and ISO
dates. `convert --values-only` streams cell values between formats without
loading the model (styles and objects are not carried).

`diff` compares two workbooks cell by cell (cached values), the same way `CI`
compares golden files: it prints the differing cells (capped by
`--max-diffs`, all of them counted) and exits `0` when the workbooks match
and `1` when they differ or cannot be read.

Run commands and examples from the repository root unless stated otherwise.
