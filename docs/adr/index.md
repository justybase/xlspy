---
description: "Architecture decision records for xlspy's format paths, native module and compatibility contracts."
---

# Architecture decisions

Short, durable records of the decisions that shape xlspy's code. They explain
the reasoning behind the module layout in [Architecture](../architecture.md);
new significant decisions get the next number.

| ADR | Decision | Status |
| --- | --- | --- |
| [0001](0001-three-path-generations.md) | Three format paths share one package layer | Accepted |
| [0002](0002-rust-accelerator-python-reference.md) | Rust is an accelerator; Python stays the reference | Accepted |
| [0003](0003-package-handle-boundary.md) | The workbook model reaches updaters through `PackageHandle` | Accepted |
| [0004](0004-no-abi3-deferred.md) | Version-specific wheels; `abi3` deferred until measured | Accepted |
| [0005](0005-preserve-untouched-parts.md) | Save edits surgically; preserve untouched parts | Accepted |
| [0006](0006-compatibility-and-non-goals.md) | Practical compatibility, explicit non-goals | Accepted |
