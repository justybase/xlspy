# ADR 0003: The workbook model reaches updaters through `PackageHandle`

- Status: Accepted
- Date: 2026-12-16

## Context

The object model (`xlspy.workbook`) opens files through `XlsxUpdater` and
`XlsbUpdater`. Reaching into updater private attributes couples the layers and
made the model depend on updater internals.

## Decision

- `_package_handle.PackageHandle` is the model's only view of an updater's
  state: staged package, sheet map, date system, chartsheets, part access,
  `apply_parts`, `recalculate` and sheet-list rewriting.
- Lower layers (readers, writers, updaters, edit mixins) never import
  `xlspy.workbook`; the model may depend on them, not the reverse.
- The boundaries are enforced by `import-linter` contracts in `pyproject.toml`
  and AST tests (`tests/test_package_handle.py`, `tests/test_import_layers.py`).
  `tests/test_import_contracts.py` checks that new XLSB/XLSX modules fall under
  the format-separation contracts automatically by prefix.

## Consequences

- A new need of the model goes into `PackageHandle`, not into ad-hoc private
  attribute access.
- New format modules that follow the `_xlsb_*`/`_xlsx_*` naming convention are
  covered by the separation test without editing a hand-maintained list.
