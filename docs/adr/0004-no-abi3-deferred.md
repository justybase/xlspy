# ADR 0004: Version-specific wheels; `abi3` deferred until measured

- Status: Accepted
- Date: 2026-12-16

## Context

Publishing one stable-ABI (`abi3`) wheel per platform would cut the wheel
matrix from one wheel per CPython version to one per platform. The native
module currently uses CPython internals outside the limited API: `tp_alloc` and
member-descriptor offsets for model cells, in-place PEP 393 string access, and
`PySequence_Fast` macros on row walks.

## Decision

Keep version-specific wheels for now. Replacing those internals would trade
speed on hot paths for build-matrix convenience. Revisit only with a measured
prototype that keeps hot-path performance within the existing performance gate
and preserves both backends' parity.

## Consequences

- Every supported CPython version (3.11–3.15) builds and tests a wheel.
- Any future `abi3` experiment is an explicit architecture change, not an
  incidental refactor.
