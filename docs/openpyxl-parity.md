---
description: "Which openpyxl APIs xlspy implements, where behaviour differs and how parity is verified."
---

# openpyxl parity

xlspy's workbook model targets practical openpyxl compatibility for reading,
editing and saving workbooks. The compatibility harness in
`tests/openpyxl_compat/` is the executable definition of that target.

**Current status (xlspy 1.5.0):** all **93** compatibility tests pass with no
open gaps or xfails. The gap manifest in
`tests/openpyxl_compat/expected_gaps.toml` is therefore empty; an unexpected
missing API fails a test instead of being recorded as an expected failure.

Status levels used while building the model:

| Level | Meaning |
| --- | --- |
| L0 | not supported |
| L1 | write/create only |
| L2 | read + preserve, no editing |
| L3 | read + edit + save |
| L4 | openpyxl-equivalent behaviour, including edge cases |

## What the harness checks

- Seven openpyxl-authored goldens (`metadata`, `objects`, `array_formulas`,
  `charts`, `images`, `chartsheet`, `long_tail`) are read by both libraries and
  compared: values, styles, metadata, object counts and no-op ZIP preservation.
- Public API surface: style keyword aliases, worksheet addressing and slices,
  workbook helpers, dict-like collections, file-object input, write-only
  styles, cross-sheet chart ranges and range helpers.
- Edits: tables, data validations, conditional formatting, named styles,
  charts, images, comments, hyperlinks, array and data-table formulas, sheet
  metadata and custom document properties, including removal and no-op saves.

`tools/compare_openpyxl_model.py` prints a semantic JSON diff for two files.
`tests/openpyxl_compat/test_gap_manifest.py` keeps this page and the gap
manifest in sync.

## Known behavioural differences

These are intentional and covered by compatibility tests:

- `ExcelReader` reports errors as `error:#DIV/0!` by default; pass
  `errors="openpyxl"` for bare `#DIV/0!` values.
- `Worksheet.append()` accepts mappings as well as sequences.
- The OOXML `showDropDown` flag is inverted by the format; xlspy exposes the
  intuitive `show_dropdown` and accepts openpyxl's `showDropDown` spelling too.
- `freeze_panes` accepts the openpyxl pane string and exposes `SheetView.pane`.
- `print_area` accepts a string or a list of ranges.
- `Cell.style` accepts a named style registered on the workbook.
- `Workbook.defined_names` is a hybrid list/dict; `Worksheet.tables` is a
  name-keyed collection that also iterates tables.
- Unstyled cells expose openpyxl's default style objects rather than `None`.
- `load_workbook()` returns formula text by default (`data_only=False`).

## Out of scope

Compatibility means openpyxl's model and practical file behaviour, not a
byte-for-byte clone of openpyxl's XML. Features openpyxl itself does not
implement (encryption, legacy `.xls`) remain outside xlspy as well. Some Excel
features are preserved without being modelled or editable — see
[Validation: Known limitations](validation.md#known-limitations) and the
[feature support table](guide/objects.md#feature-support).

## Historical milestones

The parity matrix was built in phases from October 2026:

- **Phase 0** — compatibility harness, openpyxl-authored goldens and semantic
  comparison tooling.
- **Phase 1** — public API, utilities, formula tokenizer/translator, cell and
  range helpers, error and date behaviour.
- **Phase 2** — workbook and worksheet metadata read/write, no-op preservation.
- **Phase 3** — tables, validations, conditional formatting and named styles.
- **Phase 4** — charts, images and chartsheets; the harness reached zero xfails.
- **Phases 5–6** — XLSB model loading and editing, including styles, objects,
  sheet management and layout records.
- **0.11–1.3** — array formulas, comments, pivots, slicers, timelines,
  threaded comments, columns/cells and workbook metadata parity.

Detailed release history lives in the [changelog](https://github.com/justybase/xlspy/blob/main/CHANGELOG.md)
and in the feature tables in the [guide](guide/objects.md).

## Verification

```bash
pip install pillow  # only to regenerate the images golden
python tools/make_openpyxl_goldens.py
python -m pytest tests/openpyxl_compat -q
python tools/compare_openpyxl_model.py LEFT.xlsx RIGHT.xlsx
python -m pytest tests/ -q
XLSPY_ACCEL=python python -m pytest tests/ -q
```

Excel COM is an optional hybrid gate:

```powershell
$env:XLSPY_RUN_EXCEL_COM = "1"
python -m pytest tests/ -q -p no:faulthandler
```
