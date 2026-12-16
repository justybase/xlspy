"""The guide feature tables are generated from docs/feature-matrix.toml."""

from __future__ import annotations

import pathlib
import subprocess
import sys

ROOT = pathlib.Path(__file__).resolve().parents[1]


def test_feature_matrix_blocks_are_current() -> None:
    result = subprocess.run(
        [sys.executable, str(ROOT / "tools" / "feature_matrix.py"), "--check"],
        cwd=ROOT,
        capture_output=True,
        text=True,
    )
    assert result.returncode == 0, result.stdout + result.stderr
