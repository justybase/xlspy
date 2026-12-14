"""Regenerate the Excel-written pivot fixtures in tests/data/pivot_fixtures.

Needs desktop Excel through COM (Windows). Writes three workbooks whose
pivot definitions exercise the loaded-pivot editor: several row fields with
two value fields, a hidden row item, and a page field with a selection.
"""

from __future__ import annotations

import os

OUT = os.path.join(os.path.dirname(__file__), "..", "tests", "data", "pivot_fixtures")
ROWS = [
    ["Region", "Product", "Quarter", "Sales", "Units"],
    ["North", "Coffee", "Q1", 100, 2],
    ["North", "Tea", "Q1", 50, 1],
    ["South", "Coffee", "Q1", 200, 3],
    ["South", "Tea", "Q2", 70, 1],
    ["North", "Coffee", "Q2", 150, 4],
]


def main() -> None:
    import win32com.client

    os.makedirs(OUT, exist_ok=True)
    excel = win32com.client.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False

    def base():
        book = excel.Workbooks.Add()
        sheet = book.Worksheets(1)
        sheet.Name = "Data"
        for r, row in enumerate(ROWS, start=1):
            for c, val in enumerate(row, start=1):
                sheet.Cells(r, c).Value = val
        lst = sheet.ListObjects.Add(1, sheet.Range("A1:E6"), None, 1)
        lst.Name = "SalesTable"
        cache = book.PivotCaches().Add(1, "SalesTable")
        return book, sheet, cache

    try:
        # Several row fields, two value fields (sum + average).
        book, sheet, cache = base()
        pt = cache.CreatePivotTable(sheet.Range("A8"), "PivotExcel")
        pt.PivotFields("Region").Orientation = 1
        pt.PivotFields("Region").Position = 1
        pt.PivotFields("Product").Orientation = 1
        pt.PivotFields("Product").Position = 2
        pt.PivotFields("Quarter").Orientation = 2
        sales = pt.PivotFields("Sales")
        sales.Orientation = 4
        sales.Position = 1
        units = pt.PivotFields("Units")
        units.Orientation = 4
        units.Position = 2
        pt.DataFields(1).Function = -4157  # xlSum
        pt.DataFields(2).Function = -4106  # xlAverage
        book.SaveAs(os.path.join(OUT, "multi.xlsx"), 51)
        book.Close(False)

        # A hidden row item (South is filtered out of Region).
        book, sheet, cache = base()
        pt = cache.CreatePivotTable(sheet.Range("A8"), "PivotExcel")
        pt.PivotFields("Region").Orientation = 1
        pt.PivotFields("Quarter").Orientation = 2
        sales = pt.PivotFields("Sales")
        sales.Orientation = 4
        sales.Position = 1
        pt.DataFields(1).Function = -4157
        pt.PivotFields("Region").PivotItems("South").Visible = False
        book.SaveAs(os.path.join(OUT, "hidden.xlsx"), 51)
        book.Close(False)

        # A page field with Tea hidden (only Coffee selected).
        book, sheet, cache = base()
        pt = cache.CreatePivotTable(sheet.Range("A8"), "PivotExcel")
        pt.PivotFields("Region").Orientation = 1
        pt.PivotFields("Product").Orientation = 3
        sales = pt.PivotFields("Sales")
        sales.Orientation = 4
        sales.Position = 1
        pt.DataFields(1).Function = -4157
        pt.PivotFields("Product").PivotItems("Tea").Visible = False
        book.SaveAs(os.path.join(OUT, "page.xlsx"), 51)
        book.Close(False)
    finally:
        excel.Quit()


if __name__ == "__main__":
    main()
