"""The diff coverage tool parses added lines and checks coverage reports."""

from __future__ import annotations

import importlib.util
import pathlib

ROOT = pathlib.Path(__file__).resolve().parents[1]


def _tool():
    path = ROOT / "tools" / "diff_coverage.py"
    spec = importlib.util.spec_from_file_location("_diff_coverage", path)
    assert spec is not None and spec.loader is not None
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


DIFF = """diff --git a/src/xlspy/a.py b/src/xlspy/a.py
--- a/src/xlspy/a.py
+++ b/src/xlspy/a.py
@@ -3,0 +4,2 @@
+x = 1
+y = 2
@@ -10,2 +11,0 @@
-old
-gone
diff --git a/tests/test_a.py b/tests/test_a.py
--- a/tests/test_a.py
+++ b/tests/test_a.py
@@ -1,0 +2 @@
+def test_a(): pass
"""


def test_parse_diff_keeps_only_added_source_lines() -> None:
    changed = _tool().parse_diff(DIFF)
    assert changed == {"src/xlspy/a.py": {4, 5}}


def test_coverage_evaluate_counts_executable_changed_lines() -> None:
    tool = _tool()
    document = {
        "files": {
            "src/xlspy/a.py": {"executed_lines": [4], "missing_lines": [5, 6]},
        }
    }
    total, covered, uncovered = tool.evaluate({"src/xlspy/a.py": {4, 5}}, tool.coverage_lines(document))
    assert (total, covered, uncovered) == (2, 1, ["src/xlspy/a.py:5"])


def test_coverage_paths_are_normalised() -> None:
    tool = _tool()
    document = {"files": {"D:\\\\repo\\\\src\\\\xlspy\\\\a.py": {"executed_lines": [1], "missing_lines": []}}}
    assert "src/xlspy/a.py" in tool.coverage_lines(document)
