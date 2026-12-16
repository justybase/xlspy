# ADR 0001: Three format paths share one package layer

- Status: Accepted
- Date: 2026-12-16

## Context

xlspy grew in three stages: streaming readers/writers and updaters, edit
mixins, and the openpyxl-like workbook model. New features often touch more
than one stage, and duplicating format rules causes drift.

## Decision

Keep the three public entry points (streaming, updaters, object model), but
require them to share the lower-level primitives:

- `_zip_package.ZipPackage` owns staged write-back and rollback.
- `_sheet_data.py` owns XLSX worksheet walks and row/cell replacement.
- `_xlsb_metadata.py` and the writer's record encoders own XLSB records.
- `_style_xml.py` and `_table_totals.py` own shared style and totals rules.
- Refactors must preserve unchanged output bytes and pass the performance gate.

New format logic belongs in a shared primitive first; a format-specific wrapper
calls it. A long-term convergence spike may thin the updater layer into an
adapter over the same primitives, but no big-bang rewrite is planned.

## Consequences

- Public APIs and compatibility stay stable while duplication shrinks.
- Each shared primitive needs differential tests across XLSX, XLSB, native and
  pure-Python paths.
- The [architecture page](../architecture.md) is the map of which module owns
  which concern.
