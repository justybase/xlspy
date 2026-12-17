"""XLSPY_ACCEL picks the backend at import; bad or removed settings fail loudly."""

import os
import subprocess
import sys
from pathlib import Path

import pytest

SRC = str(Path(__file__).resolve().parents[1] / "src")


def _import_accel(**env_overrides: str) -> subprocess.CompletedProcess:
    env = {k: v for k, v in os.environ.items() if k not in ("XLSPY_ACCEL", "XLSPY_DISABLE_C_EXT")}
    env.update(env_overrides, PYTHONPATH=SRC)
    return subprocess.run(
        [sys.executable, "-c", "from xlspy import _accel; print(_accel.ACCEL_MODE, _accel.HAVE_NATIVE)"],
        env=env,
        capture_output=True,
        text=True,
        encoding="utf-8",
        check=False,
    )


def test_python_mode_disables_the_native_module():
    proc = _import_accel(XLSPY_ACCEL="python")
    assert proc.returncode == 0, proc.stderr
    assert proc.stdout.split() == ["python", "False"]


def test_an_unknown_mode_is_an_import_error():
    proc = _import_accel(XLSPY_ACCEL="c")
    assert proc.returncode != 0
    assert "XLSPY_ACCEL must be one of" in proc.stderr


def test_inline_encoder_probe_recognizes_the_old_signature():
    from xlspy import _accel

    def old_style(row, row_idx, style_ids=None, fmt_xf=None, row_header=None, cell_hook=None):
        return b""

    assert _accel._inline_encoder_supports_sst(old_style) is False
    assert _accel._inline_encoder_supports_sst(None) is False


def test_inline_encoder_with_sst_declines_on_a_stale_native(monkeypatch):
    from xlspy import _accel

    def old_style(*args):
        raise TypeError("takes from 2 to 6 positional arguments but 10 were given")

    monkeypatch.setattr(_accel, "_native_encode_xlsb_row_inline", old_style)
    monkeypatch.setattr(_accel, "_inline_supports_sst", False)
    assert _accel.encode_xlsb_row_inline(["a"], 1, None, None, None, None, {}, [], 1, 1) is None


def test_inline_encoder_requires_sst_counts_with_the_table():
    from xlspy import _accel

    if not _accel.HAVE_NATIVE or not _accel._inline_supports_sst:
        pytest.skip("native inline encoder with SST support not available")
    from xlspy import _rs_core

    key = ("rich", "text", ((0, 1),))
    with pytest.raises(TypeError, match="sst_uniq and sst_all"):
        _rs_core.encode_xlsb_row_inline(["a"], 1, None, None, None, None, {key: 0}, [key])
    # With the counts the existing entry keeps its index instead of colliding.
    result = _rs_core.encode_xlsb_row_inline(["a"], 1, None, None, None, None, {key: 0}, [key], 1, 1)
    assert result is not None


@pytest.mark.parametrize("value", ["0", "1"])
def test_the_removed_c_extension_switch_is_an_import_error(value):
    proc = _import_accel(XLSPY_DISABLE_C_EXT=value)
    assert proc.returncode != 0
    assert "XLSPY_DISABLE_C_EXT was removed; set XLSPY_ACCEL=python" in proc.stderr
