"""Read workbooks written by desktop Excel 365, without Excel on the test machine.

``tools/make_excel_fixtures.py`` produces the files and the manifest; CI only
reads the committed corpus.  The manifest keeps the Excel build and the file
hashes visible, so a refresh is an explicit commit rather than a silent drift.
"""

import datetime as dt
import hashlib
import json
from pathlib import Path

import pytest

from xlspy import CellRichText, ExcelReader, load_workbook

FIXTURES = Path(__file__).with_name("data") / "excel_365"
MANIFEST = FIXTURES / "manifest.json"


def _manifest():
    return json.loads(MANIFEST.read_text(encoding="utf-8"))


def test_the_corpus_matches_its_manifest():
    manifest = _manifest()
    assert manifest["excel"]["version"].startswith("16.")
    assert set(manifest["files"]) == {"features.xlsx", "features.xlsb", "rich_formulas.xlsx", "rich_formulas.xlsb"}
    for name, expected in manifest["files"].items():
        assert hashlib.sha256((FIXTURES / name).read_bytes()).hexdigest() == expected, name


@pytest.mark.parametrize("suffix", ["xlsx", "xlsb"])
def test_excel_rows_read_with_values_and_dates(suffix):
    path = FIXTURES / f"features.{suffix}"
    with ExcelReader(str(path)) as reader:
        rows = reader.read_all("Data")
    assert rows[0] == ["name", "value", "date", "link", "merged", None]
    assert rows[1] == [
        "alpha",
        12500,
        dt.datetime(2024, 1, 1),
        "https://example.com/excel-fixture",
        None,
        None,
    ]
    assert rows[2][0] == "beta"
    assert rows[2][1] == 8400
    assert rows[2][2] == dt.datetime(2024, 2, 6)
    # Excel's cached formula result: the reader shows it, the model shows the text.
    assert rows[3][0] == "total"
    assert rows[3][1] == 20900


@pytest.mark.parametrize("suffix", ["xlsx", "xlsb"])
def test_excel_model_reads_styles_objects_and_metadata(suffix):
    workbook = load_workbook(FIXTURES / f"features.{suffix}")
    try:
        sheet = workbook["Data"]
        assert sheet.max_row == 4
        assert sheet.max_column == 6
        assert sheet["B1"].font.bold is True
        assert sheet["B1"].fill.fill_type == "solid"
        assert sheet["B1"].fill.start_color.rgb == "FF183C52"
        assert sheet["B2"].number_format == "#,##0"
        # Excel escapes the y's and the dash in the stored format code.
        assert sheet["C2"].number_format.replace("\\", "") == "yyyy-mm-dd"
        assert sheet["B4"].formula == "SUM(B2:B3)"
        assert sheet["D2"].hyperlink.target == "https://example.com/excel-fixture"
        assert sheet["A1"].comment.text == "Written by Excel for the read-only corpus"
        assert list(sheet.merged_cells) == ["E1:F1"]
        assert [table.ref for table in sheet.tables] == ["A1:C3"]
    finally:
        workbook.close()


@pytest.mark.parametrize("suffix", ["xlsx", "xlsb"])
def test_excel_rich_formulas_read_cached_values(suffix):
    path = FIXTURES / f"rich_formulas.{suffix}"
    with ExcelReader(str(path)) as reader:
        rows = reader.read_all("Formulas")
    # Excel's cached results, computed by Excel when the corpus was written.
    assert rows[1] == ["apple", 10, 2, None, 15, 21, 65, "error:#DIV/0!"]
    assert rows[2] == ["pear", 25, 1, None, "none", "pear-25", "big"]
    assert rows[3] == ["apple", 5, 4, None, 25, "apple, pear"]
    assert rows[7][0] == "zażółć gęślą jaźń — π ✓"
    assert rows[7][1] == dt.datetime(2024, 2, 6, 12, 0)
    assert rows[8][0] is True


@pytest.mark.parametrize("suffix", ["xlsx", "xlsb"])
def test_excel_rich_formulas_read_formula_texts(suffix):
    # The 365 functions keep Excel's storage spelling in both formats.
    expected = {
        "E2": "SUMIF(A2:A4,A2,B2:B4)",
        "E3": 'IFERROR(1/0,"none")',
        "E4": '_xlfn.XLOOKUP("pear",A2:A4,B2:B4)',
        "F2": "_xlfn.LET(_xlpm.x,B2*2,_xlpm.x+1)",
        "F3": '_xlfn.CONCAT(A3,"-",B3)',
        "F4": '_xlfn.TEXTJOIN(", ",TRUE,A2:A3)',
        "G2": "SUMPRODUCT(B2:B4,C2:C4)",
        "G3": 'IF(B3>=25,"big","small")',
        "H2": "1/0",
    }
    workbook = load_workbook(FIXTURES / f"rich_formulas.{suffix}")
    try:
        sheet = workbook["Formulas"]
        assert {ref: sheet[ref].formula for ref in expected} == expected
    finally:
        workbook.close()


def test_excel_rich_text_runs_read_in_xlsx_as_runs():
    workbook = load_workbook(FIXTURES / "rich_formulas.xlsx", rich_text=True)
    try:
        sheet = workbook["Formulas"]
        total = sheet["A6"].value
        assert isinstance(total, CellRichText)
        assert str(total) == "Total: 42 units"
        assert [str(part) for part in total] == ["Total: ", "42", " units"]
        assert total[1].font.b is True
        assert total[2].font.i is True
        labelled = sheet["A7"].value
        assert isinstance(labelled, CellRichText)
        assert str(labelled) == "alpha-beta"
        assert str(labelled[-1]) == "beta"
        assert labelled[-1].font.color.rgb == "FFFF0000"
    finally:
        workbook.close()


def test_excel_rich_text_runs_read_in_xlsb_as_text():
    # The XLSB model loader returns the plain text of a rich string in both
    # backends; the runs are read in XLSX only (see the test above).
    workbook = load_workbook(FIXTURES / "rich_formulas.xlsb", rich_text=True)
    try:
        sheet = workbook["Formulas"]
        assert sheet["A6"].value == "Total: 42 units"
        assert sheet["A7"].value == "alpha-beta"
    finally:
        workbook.close()
