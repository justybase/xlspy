"""The XLSB writer keeps typical workbooks in the native row encoder.

``count_paths`` (native_paths.py) counts the rows Python had to write cell by cell
and the per-cell calls into Python. The scenarios that are expected to be fast must
stay at zero; a first row for each new style variant is the one allowed exception
(Python registers the style, the following rows are native). No scenario carries
a known gap today; one that gains a gap gets ``gap=`` set and an xfail marker here.
"""

from unittest import mock

import pytest
from native_paths import SCENARIOS, Scenario, write

from xlspy import _accel, _xlsb_writer_bin

pytestmark = pytest.mark.skipif(not _accel.HAVE_NATIVE, reason="native extension not built")

ROWS = 600


def _id(scenario: Scenario) -> str:
    return scenario.name


@pytest.mark.parametrize("scenario", [s for s in SCENARIOS if s.gap is None], ids=_id)
def test_typical_workbooks_are_written_natively(tmp_path, scenario):
    counts = write(scenario, ROWS, tmp_path / "a.xlsb")
    assert counts["python_rows"] <= scenario.max_python_rows, dict(counts)
    assert counts["native"] >= ROWS, dict(counts)
    if scenario.max_scalar_hook is not None:
        assert counts["scalar_hook"] <= scenario.max_scalar_hook, dict(counts)


def test_counters_see_the_python_rows(tmp_path):
    """The counters are not blind: with the native inline encoder disabled,
    rich text with inline strings does go through Python."""
    scenario = next(s for s in SCENARIOS if s.name == "rich text, inline strings")
    with mock.patch.object(_xlsb_writer_bin, "encode_xlsb_row_inline", return_value=None):
        counts = write(scenario, 50, tmp_path / "a.xlsb")
    assert counts["python_rows"] >= 50
