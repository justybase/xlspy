# ADR 0002: Rust is an accelerator; Python stays the reference

- Status: Accepted
- Date: 2026-12-16

## Context

The native module (`rust/xlspy_core`, built with PyO3) makes large reads,
writes, model loading and edits fast. A second implementation can drift.

## Decision

- Every feature works in pure Python; `XLSPY_ACCEL=python` disables native code
  and remains a fully supported backend.
- Native entry points return a fallback signal when they cannot handle an
  input; Python handles the rest.
- `_accel.py` is the only module that imports `_rs_core`. Every native export
  must be listed, stubbed in `_rs_core.pyi`, dispatched and covered by parity
  tests; `tests/test_native_manifest.py` enforces the list.
- CI runs the suite on both backends and combines branch coverage. Native
  coverage has a floor and is ratcheted upward.
- A Rust panic is never exposed as a crash-adjacent error: read entry points
  report it as `InvalidFileError`.

## Consequences

- New native fast paths need a Python counterpart or a documented fallback and
  parity tests before they are enabled.
- Performance work targets native hot paths but must also keep the fallback
  within its budget.
