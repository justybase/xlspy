"""The Rust coverage tool parses LCOV line totals for its floor check."""

from __future__ import annotations

import importlib.util
import pathlib

ROOT = pathlib.Path(__file__).resolve().parents[1]


def _tool():
    path = ROOT / "tools" / "rust_coverage.py"
    spec = importlib.util.spec_from_file_location("_rust_coverage", path)
    assert spec is not None and spec.loader is not None
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


def test_lcov_line_totals_summary(tmp_path):
    lcov = tmp_path / "lcov.info"
    lcov.write_text(
        "SF:src/a.rs\nLF:10\nLH:8\nend_of_record\nSF:src/b.rs\nLF:5\nLH:5\nend_of_record\n", encoding="utf-8"
    )
    assert _tool()._lcov_line_totals(lcov) == (15, 13)
