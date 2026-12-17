"""Generate small workbooks with desktop Excel for the CI read-only corpus.

Excel writes both files (XLSX and XLSB); CI then reads them without Excel.
The manifest records the Excel version and build, so a fixture refresh is
visible in the diff.  Run on Windows with Excel installed:

    python tools/make_excel_fixtures.py

Microsoft 365 reports version 16.0, like Excel 2016+; the build number
distinguishes the installation.
"""

from __future__ import annotations

import datetime as dt
import hashlib
import json
import pathlib
import sys

ROOT = pathlib.Path(__file__).resolve().parents[1]
OUT = ROOT / "tests" / "data" / "excel_365"

# Excel's enum values (win32com constants are not populated without EnsureDispatch).
XL_OPENXML_WORKBOOK = 51
XL_EXCEL12 = 50
XL_SRC_RANGE = 1
XL_YES = 1


def _fill_sheet(sheet) -> None:
    sheet.Name = "Data"
    sheet.Range("A1").Value = "name"
    sheet.Range("B1").Value = "value"
    sheet.Range("C1").Value = "date"
    sheet.Range("D1").Value = "link"
    sheet.Range("A2").Value = "alpha"
    sheet.Range("B2").Value = 12500
    # Value2 is the raw serial, so the fixture does not depend on the machine's
    # timezone (COM converts a Python datetime through UTC).
    sheet.Range("C2").Value2 = 45292  # 2024-01-01
    sheet.Range("A3").Value = "beta"
    sheet.Range("B3").Value = 8400
    sheet.Range("C3").Value2 = 45328  # 2024-02-06
    sheet.Range("A4").Value = "total"
    sheet.Range("B4").Formula = "=SUM(B2:B3)"

    header = sheet.Range("A1:D1")
    header.Font.Bold = True
    header.Interior.Color = 0x523C18  # BGR of RGB(24, 60, 82)
    header.Font.Color = 0xFFFFFF
    sheet.Range("B2:B3").NumberFormat = "#,##0"
    sheet.Range("C2:C3").NumberFormat = "yyyy-mm-dd"

    sheet.Hyperlinks.Add(
        Anchor=sheet.Range("D2"),
        Address="https://example.com/excel-fixture",
        TextToDisplay="fixture",
    )
    sheet.Range("A1").AddComment("Written by Excel for the read-only corpus")

    sheet.Range("E1").Value = "merged"
    sheet.Range("E1:F1").Merge()

    # A real table: Excel writes the table part and structured references.
    sheet.ListObjects.Add(XL_SRC_RANGE, sheet.Range("A1:C3"), None, XL_YES)


def _characters_from(cell, start):
    """The Characters object from ``start`` to the end of the cell text.

    ``Range.Characters(start, length)`` cannot be called through pywin32's
    dynamic dispatch (the length argument never arrives; the call itself
    fails), so the raw IDispatch is invoked with the start alone and the
    runs are formatted from their start to the end of the text, segment by
    segment, resetting the attributes a later segment does not keep.
    """
    import win32com.client

    ole = cell._oleobj_
    dispid = ole.GetIDsOfNames("Characters")
    return win32com.client.Dispatch(ole.Invoke(dispid, 0, 2, 9, (start,)))


def _fill_rich_formulas_sheet(sheet) -> None:
    """Rich-text runs and 365-era formulas, as Excel itself stores them.

    The formulas exercise different BIFF12 tokens in the XLSB twin and
    ``_xlfn.`` names in the XLSX one; the rich cells exercise Characters()
    font runs, which Excel stores as shared-string formatting runs.
    """
    sheet.Name = "Formulas"
    for ref, value in (
        ("A1", "label"),
        ("B1", "amount"),
        ("C1", "qty"),
        ("A2", "apple"),
        ("B2", 10),
        ("C2", 2),
        ("A3", "pear"),
        ("B3", 25),
        ("C3", 1),
        ("A4", "apple"),
        ("B4", 5),
        ("C4", 4),
    ):
        sheet.Range(ref).Value = value
    sheet.Range("E2").Formula = "=SUMIF(A2:A4,A2,B2:B4)"
    sheet.Range("E3").Formula = '=IFERROR(1/0,"none")'
    sheet.Range("E4").Formula = '=XLOOKUP("pear",A2:A4,B2:B4)'
    sheet.Range("F2").Formula = "=LET(x,B2*2,x+1)"
    sheet.Range("F3").Formula = '=CONCAT(A3,"-",B3)'
    sheet.Range("F4").Formula = '=TEXTJOIN(", ",TRUE,A2:A3)'
    sheet.Range("G2").Formula = "=SUMPRODUCT(B2:B4,C2:C4)"
    sheet.Range("G3").Formula = '=IF(B3>=25,"big","small")'
    sheet.Range("H2").Formula = "=1/0"

    sheet.Range("A6").Value = "Total: 42 units"
    _characters_from(sheet.Range("A6"), 8).Font.Bold = True
    _characters_from(sheet.Range("A6"), 10).Font.Bold = False
    _characters_from(sheet.Range("A6"), 10).Font.Italic = True
    sheet.Range("A7").Value = "alpha-beta"
    _characters_from(sheet.Range("A7"), 1).Font.Bold = True
    _characters_from(sheet.Range("A7"), 6).Font.Bold = False
    _characters_from(sheet.Range("A7"), 7).Font.Color = 0x0000FF  # BGR red

    sheet.Range("A8").Value = "zażółć gęślą jaźń — π ✓"
    sheet.Range("A9").Value = True
    sheet.Range("B8").Value2 = 45328.5  # 2024-02-06 12:00
    sheet.Range("B8").NumberFormat = "yyyy-mm-dd hh:mm"


def main() -> int:
    if sys.platform != "win32":
        print("Excel fixtures need Windows and a desktop Excel installation", file=sys.stderr)
        return 1
    try:
        import win32com.client  # type: ignore[import-not-found]
    except ImportError:
        print("pywin32 is required: pip install pywin32", file=sys.stderr)
        return 1

    OUT.mkdir(parents=True, exist_ok=True)
    app = win32com.client.DispatchEx("Excel.Application")
    try:
        app.Visible = False
        app.DisplayAlerts = False
        app.EnableEvents = False
        version, build = str(app.Version), str(app.Build)
        workbook = app.Workbooks.Add()
        try:
            _fill_sheet(workbook.Worksheets(1))
            workbook.SaveAs(str(OUT / "features.xlsx"), FileFormat=XL_OPENXML_WORKBOOK)
            workbook.SaveAs(str(OUT / "features.xlsb"), FileFormat=XL_EXCEL12)
        finally:
            workbook.Close(SaveChanges=False)
        workbook = app.Workbooks.Add()
        try:
            _fill_rich_formulas_sheet(workbook.Worksheets(1))
            workbook.SaveAs(str(OUT / "rich_formulas.xlsx"), FileFormat=XL_OPENXML_WORKBOOK)
            workbook.SaveAs(str(OUT / "rich_formulas.xlsb"), FileFormat=XL_EXCEL12)
        finally:
            workbook.Close(SaveChanges=False)
    finally:
        app.Quit()

    manifest = {
        "excel": {
            "version": version,
            "build": build,
        },
        "generated": dt.date.today().isoformat(),
        "files": {
            name: hashlib.sha256((OUT / name).read_bytes()).hexdigest()
            for name in ("features.xlsx", "features.xlsb", "rich_formulas.xlsx", "rich_formulas.xlsb")
        },
    }
    (OUT / "manifest.json").write_text(json.dumps(manifest, indent=2) + "\n", encoding="utf-8")
    print(f"wrote {OUT} with Excel {version} ({build})")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
