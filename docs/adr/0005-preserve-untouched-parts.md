# ADR 0005: Save edits surgically; preserve untouched parts

- Status: Accepted
- Date: 2026-12-16

## Context

xlspy edits workbooks written by Excel, openpyxl and other producers. A model
round trip that reserializes the whole package can drop unknown extensions,
VBA projects, pivots, drawings or namespace prefixes and can make Excel report
repairs.

## Decision

- Loading and saving without edits keeps every untouched ZIP part byte for
  byte; a no-op save is a package copy, not a rewrite.
- Editing a loaded workbook patches only the affected parts, rows, cells,
  styles or binary records. Unknown sibling features stay as they are.
- Unsupported edits fail before anything is written with
  `UnsupportedFeatureError` naming the feature; nothing is silently dropped.
- New and loaded writers share the same format encoders where possible.

## Consequences

- Every new editable feature needs tests for: edit, untouched neighbours,
  no-op preservation, and Excel COM validation where format behaviour is not
  obvious.
- Deterministic output and byte-identical no-op saves are regression gates.
