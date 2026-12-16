# ADR 0006: Practical compatibility, explicit non-goals

- Status: Accepted
- Date: 2026-12-16

## Context

Microsoft Excel has decades of features. Chasing full parity would dilute
quality on the common workflows: reliable reading, writing, streaming and
template editing of XLSX/XLSB/XLSM without requiring Excel or runtime
dependencies.

## Decision

- Prioritise features that make editing existing workbooks predictable and
  that preserve Excel compatibility (files open without repair).
- Keep the core library dependency-free; pandas, polars, fsspec and other
  integrations stay optional extras.
- Explicit non-goals: formula evaluation, file encryption, legacy `.xls`, and
  authoring VBA code. Embedding an existing `vbaProject.bin` is supported.
- Features that are preserved but not modelled are documented as such and are
  candidates for read-only inventory or clear early diagnostics rather than
  silent loss.
- Public API follows semantic versioning; user-visible changes go through the
  changelog.

## Consequences

- Feature requests are evaluated against editing reliability, compatibility
  and dependency-free guarantees before adding another object type.
- Documentation must clearly separate supported, preserved-only and out-of-scope
  features.
