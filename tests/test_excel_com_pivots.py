"""Opt-in checks in Microsoft Excel (COM): a pivot table written by XlsxWriter
or XlsbWriter opens in Excel, refreshes, and shows the range and the numbers
the writer pre-renders. Set XLSPY_RUN_EXCEL_COM=1 to run.

Labels are not compared: Excel localises them ("Row Labels" becomes
"Etykiety wierszy" in Polish) when it refreshes the pivot on open.
"""

import datetime
import io
import time

import openpyxl
import pytest

pytestmark = pytest.mark.com  # skipped unless XLSPY_RUN_EXCEL_COM=1 (conftest.py)

from xlspy import (  # noqa: E402
    ExcelTable,
    PivotSlicer,
    PivotTable,
    PivotValue,
    Timeline,
    XlsbWriter,
    XlsxWriter,
    load_workbook,
)

ROWS = [
    ["Region", "Product", "Quarter", "Sales", "Units"],
    ["North", "Coffee", 1, 1200, 40],
    ["North", "Tea", 1, 800, 50],
    ["South", "Coffee", 1, 1500, 55],
    ["South", "Tea", 2, 700, 30],
    ["East", "Coffee", 2, 900, 33],
    ["East", "Tea", 2, 1100, 60],
    ["North", "Coffee", 2, 1300, 44],
    ["South", "Coffee", 2, 1600, 58],
]


def _table_pivot(**kwargs):
    kwargs.setdefault("location", "A12")
    return PivotTable(source="SalesTable", **kwargs)


CASES = {
    "row_one_value": (
        {"rows": "Region", "values": "Sales"},
        "Data",
        "A12:B16",
    ),
    "row_several_values": (
        {"rows": "Region", "values": ["Sales", "Units"]},
        "Data",
        "A12:C16",
    ),
    "row_column_one_value": (
        {"rows": "Region", "columns": "Quarter", "values": "Sales"},
        "Data",
        "A12:D17",
    ),
    "row_column_several_values": (
        {"rows": "Region", "columns": "Quarter", "values": ["Sales", "Units"]},
        "Data",
        "A12:G18",
    ),
    # TableRange2 takes in the page field above the report.
    "row_average_with_filter": (
        {"rows": "Region", "values": [PivotValue("Units", "average")], "filters": "Product"},
        "Data",
        "A10:B16",
    ),
    "row_column_with_filter": (
        {"rows": "Region", "columns": "Quarter", "values": "Sales", "filters": "Product"},
        "Data",
        "A10:D17",
    ),
    "text_column_field": (
        {"rows": "Region", "columns": "Product", "values": "Sales"},
        "Data",
        "A12:D17",
    ),
    "count": (
        {"rows": "Region", "values": [PivotValue("Sales", "count")]},
        "Data",
        "A12:B16",
    ),
    "min": (
        {"rows": "Region", "values": [PivotValue("Sales", "min")]},
        "Data",
        "A12:B16",
    ),
    "max": (
        {"rows": "Region", "values": [PivotValue("Sales", "max")]},
        "Data",
        "A12:B16",
    ),
    "other_sheet": (
        {"rows": "Region", "values": "Sales", "location": "A3", "sheet": "Summary"},
        "Summary",
        "A3:B7",
    ),
    "other_sheet_row_column_several_values": (
        {"rows": "Region", "columns": "Quarter", "values": ["Sales", "Units"], "location": "B2", "sheet": "Summary"},
        "Summary",
        "B2:H8",
    ),
}


def _retry(call):
    """Run ``call``, retrying while Excel rejects calls because it is busy."""
    import pywintypes

    rejected = -2147418111  # RPC_E_CALL_REJECTED
    for attempt in range(20):
        try:
            return call()
        except pywintypes.com_error as error:
            if error.hresult != rejected or attempt == 19:
                raise
            time.sleep(0.5)
    return None


def _open(excel, path):
    """Open read-only, retrying the calls Excel rejects while it is busy."""
    return _retry(lambda: excel.Workbooks.Open(str(path), 0, True))


WRITERS = [(XlsxWriter, "xlsx"), (XlsbWriter, "xlsb")]


def _write(path, pivot_kwargs, writer, *, summary=False):
    out = io.BytesIO()
    with writer(out) as w:
        w.add_sheet("Data")
        w.write_sheet(
            ROWS,
            tables=[ExcelTable("SalesTable", "A1:E9")],
            pivots=[_table_pivot(**pivot_kwargs)],
        )
        if summary:
            w.add_sheet("Summary")
            w.write_sheet([])
    path.write_bytes(out.getvalue())


def _written_cells(path, sheet, ref):
    """The cells the writer pre-rendered for ``ref``."""
    if path.suffix == ".xlsb":
        book = load_workbook(path)
        try:
            return [[cell.value for cell in row] for row in book[sheet][ref]]
        finally:
            book.close()
    return [[cell.value for cell in row] for row in openpyxl.load_workbook(path)[sheet][ref]]


def _excel_range(excel, path, sheet):
    """The first pivot's ``TableRange2`` address and values after Excel refreshes it.

    The refresh is explicit: when it fails Excel keeps the cells the writer
    rendered, so reading them alone would pass for a pivot Excel cannot build.
    """
    workbook = _open(excel, path)
    try:
        pivot_table = _retry(lambda: workbook.Worksheets(sheet).PivotTables(1))
        _retry(lambda: pivot_table.RefreshTable())
        target = _retry(lambda: pivot_table.TableRange2)
        # pywin32 exposes Address as a property ("$A$12:$B$16" with the default arguments).
        return _retry(lambda: target.Address).replace("$", ""), _retry(lambda: target.Value2)
    finally:
        _retry(lambda: workbook.Close(False))


@pytest.mark.parametrize(("writer", "extension"), WRITERS)
def test_pivot_still_refreshes_after_the_workbook_is_loaded_and_saved(
    tmp_path,
    excel,
    writer,
    extension,
):
    source = tmp_path / f"source.{extension}"
    _write(source, {"rows": "Region", "columns": "Quarter", "values": "Sales"}, writer)
    book = load_workbook(source)
    try:
        book["Data"]["H1"] = "added after loading"
        copy = tmp_path / f"copy.{extension}"
        book.save(copy)
    finally:
        book.close()

    address, actual = _excel_range(excel, copy, "Data")
    assert address == "A12:D17"
    assert actual[-1][-1] == 9100


@pytest.mark.parametrize(("writer", "extension"), WRITERS)
@pytest.mark.parametrize("name", sorted(CASES))
def test_excel_lays_out_the_pivot_as_written(tmp_path, excel, name, writer, extension):
    pivot_kwargs, sheet, ref = CASES[name]
    path = tmp_path / f"{name}.{extension}"
    _write(path, pivot_kwargs, writer, summary=sheet == "Summary")
    expected = _written_cells(path, sheet, ref)

    address, actual = _excel_range(excel, path, sheet)
    assert address == ref

    for row_index, row in enumerate(expected):
        for column_index, value in enumerate(row):
            excel_value = actual[row_index][column_index]
            where = f"{name}: row {row_index + 1}, column {column_index + 1}"
            if isinstance(value, (int, float)) or isinstance(excel_value, (int, float)):
                assert isinstance(value, (int, float)), f"{where}: Excel shows {excel_value!r}"
                assert isinstance(excel_value, (int, float)), f"{where}: Excel shows {excel_value!r}"
                assert excel_value == pytest.approx(value), where


def _pivot_grid(excel, path, sheet):
    """The first pivot's rendered values as Excel shows them on open (no refresh)."""
    workbook = _open(excel, path)
    try:
        pivot_table = _retry(lambda: workbook.Worksheets(sheet).PivotTables(1))
        return {
            "name": _retry(lambda: pivot_table.Name),
            "field_name": _retry(lambda: pivot_table.DataFields(1).Name),
            "function": _retry(lambda: pivot_table.DataFields(1).Function),
            "values": _retry(lambda: pivot_table.TableRange2.Value2),
        }
    finally:
        _retry(lambda: workbook.Close(False))


def test_excel_opens_the_xlsb_after_its_pivot_is_removed(tmp_path, excel):
    path = tmp_path / "removed.xlsb"
    table = ExcelTable("SalesTable", "A1:B3")
    with XlsbWriter(path) as writer:
        writer.add_sheet("Data")
        writer.write_sheet(
            [["Region", "Sales"], ["North", 100], ["South", 50]],
            tables=[table],
            pivots=[PivotTable(source=table, rows="Region", values="Sales", location="A5", name="PivotExcel")],
        )
    book = load_workbook(path)
    try:
        book["Data"].pivots.pop(0)
        book.save(path)
    finally:
        book.close()

    workbook = _open(excel, path)
    try:
        assert workbook.Worksheets("Data").PivotTables().Count == 0
        assert workbook.Worksheets("Data").Range("A5").Value is None
    finally:
        _retry(lambda: workbook.Close(False))


def test_excel_filters_the_pivot_with_xlspys_slicer(tmp_path, excel):
    path = tmp_path / "slicer.xlsx"
    table = ExcelTable("SalesTable", "A1:B3")
    with XlsxWriter(path) as writer:
        writer.add_sheet("Data")
        writer.write_sheet(
            [["Region", "Sales"], ["North", 100], ["South", 50]],
            tables=[table],
            pivots=[PivotTable(source=table, rows="Region", values="Sales", location="A5", name="PivotExcel")],
            pivot_slicers=[PivotSlicer("PivotExcel", "Region", anchor="D2")],
        )

    workbook = _open(excel, path)
    try:
        assert _retry(lambda: workbook.SlicerCaches.Count) == 1
        cache = _retry(lambda: workbook.SlicerCaches(1))
        assert cache.Name == "Slicer_Region"
        pivot_table = _retry(lambda: workbook.Worksheets("Data").PivotTables(1))
        _retry(lambda: pivot_table.RefreshTable())
        items = cache.SlicerItems
        _retry(lambda: setattr(items(1), "Selected", False))  # deselect North
        grid = _retry(lambda: pivot_table.TableRange2.Value2)
        flat = [value for row in grid for value in row]
        assert "South" in flat and "North" not in flat
    finally:
        _retry(lambda: workbook.Close(False))


def test_excel_shows_xlspys_timeline(tmp_path, excel):
    path = tmp_path / "timeline.xlsx"
    rows = [
        ["Region", "OrderDate", "Sales"],
        ["North", datetime.date(2024, 1, 5), 100],
        ["South", datetime.date(2024, 2, 10), 50],
        ["North", datetime.date(2024, 3, 15), 70],
    ]
    table = ExcelTable("SalesTable", "A1:C4")
    with XlsxWriter(path) as writer:
        writer.add_sheet("Data")
        writer.write_sheet(
            rows,
            tables=[table],
            pivots=[PivotTable(source=table, rows="OrderDate", values="Sales", location="A6", name="PivotExcel")],
            timelines=[Timeline("PivotExcel", "OrderDate", anchor="E2")],
        )

    workbook = _open(excel, path)
    try:
        assert _retry(lambda: workbook.SlicerCaches.Count) == 1
        cache = _retry(lambda: workbook.SlicerCaches(1))
        assert cache.Name == "Timeline_OrderDate"
        assert _retry(lambda: cache.Slicers.Count) == 1
    finally:
        _retry(lambda: workbook.Close(False))


def test_excel_filters_the_pivot_with_xlspys_xlsb_slicer(tmp_path, excel):
    path = tmp_path / "slicer.xlsb"
    table = ExcelTable("SalesTable", "A1:B3")
    with XlsbWriter(path) as writer:
        writer.add_sheet("Data")
        writer.write_sheet(
            [["Region", "Sales"], ["North", 100], ["South", 50]],
            tables=[table],
            pivots=[PivotTable(source=table, rows="Region", values="Sales", location="A5", name="PivotExcel")],
            pivot_slicers=[PivotSlicer("PivotExcel", "Region", anchor="D2")],
        )

    workbook = _open(excel, path)
    try:
        assert _retry(lambda: workbook.SlicerCaches.Count) == 1
        cache = _retry(lambda: workbook.SlicerCaches(1))
        assert cache.Name == "Slicer_Region"
        pivot_table = _retry(lambda: workbook.Worksheets("Data").PivotTables(1))
        _retry(lambda: pivot_table.RefreshTable())
        items = cache.SlicerItems
        _retry(lambda: setattr(items(1), "Selected", False))  # deselect North
        grid = _retry(lambda: pivot_table.TableRange2.Value2)
        flat = [value for row in grid for value in row]
        assert "South" in flat and "North" not in flat
    finally:
        _retry(lambda: workbook.Close(False))


def test_excel_reads_an_edited_pivot_without_a_refresh(tmp_path, excel):
    path = tmp_path / "edited.xlsx"
    _write(path, {"rows": "Region", "values": "Sales"}, XlsxWriter)
    book = load_workbook(path)
    try:
        pivot = book["Data"].pivots[0]
        pivot.data_fields[0].function = "average"
        pivot.data_fields[0].name = "Average Sales"
        pivot.name = "PivotEdited"
        book.save(path)
    finally:
        book.close()

    info = _pivot_grid(excel, path, "Data")
    assert info["name"] == "PivotEdited"
    assert info["field_name"] == "Average Sales"
    assert info["function"] == -4106  # xlAverage
    by_label = {row[0]: row[1] for row in info["values"] if row[0] is not None}
    assert by_label["North"] == pytest.approx(3300 / 3)
    assert by_label["Grand Total"] == pytest.approx(9100 / 8)


def _fixture_copy(tmp_path, name):
    import pathlib

    source = pathlib.Path(__file__).parent / "data" / "pivot_fixtures" / name
    target = tmp_path / name
    target.write_bytes(source.read_bytes())
    return target


def test_excel_reads_an_edited_xlsb_pivot(tmp_path, excel):
    path = tmp_path / "edited.xlsb"
    _write(path, {"rows": "Region", "values": "Sales"}, XlsbWriter)
    book = load_workbook(path)
    try:
        pivot = book["Data"].pivots[0]
        pivot.data_fields[0].function = "average"
        pivot.data_fields[0].name = "Average Sales"
        book.save(path)
    finally:
        book.close()

    workbook = _open(excel, path)
    try:
        pivot_table = _retry(lambda: workbook.Worksheets("Data").PivotTables(1))
        assert pivot_table.DataFields(1).Function == -4106  # xlAverage
        grid = _retry(lambda: pivot_table.TableRange2.Value2)
        by_label = {row[0]: row[1] for row in grid if row[0] is not None}
        assert by_label["North"] == pytest.approx(1100.0)
        assert by_label["Grand Total"] == pytest.approx(1137.5)
    finally:
        _retry(lambda: workbook.Close(False))


def test_excel_reads_an_edited_multi_field_pivot(tmp_path, excel):
    path = _fixture_copy(tmp_path, "multi.xlsx")
    book = load_workbook(path)
    try:
        pivot = book["Data"].pivots[0]
        assert pivot.row_fields == ("Region", "Product")
        pivot.data_fields[0].function = "average"
        book.save(path)
    finally:
        book.close()

    workbook = _open(excel, path)
    try:
        pivot_table = _retry(lambda: workbook.Worksheets("Data").PivotTables(1))
        assert pivot_table.DataFields(1).Function == -4106  # xlAverage
        grid = _retry(lambda: pivot_table.TableRange2.Value2)
        flat = [value for row in grid for value in row if isinstance(value, (int, float))]
        # North subtotal Q1 averages its two rows; the grand total averages all five.
        assert 75.0 in flat
        assert 114.0 in flat
    finally:
        _retry(lambda: workbook.Close(False))


@pytest.mark.parametrize(("writer", "extension"), WRITERS)
def test_excel_reads_a_pivot_with_an_added_value_field(tmp_path, excel, writer, extension):
    path = tmp_path / f"added.{extension}"
    _write(path, {"rows": "Region", "columns": "Quarter", "values": "Sales"}, writer)
    book = load_workbook(path)
    try:
        from xlspy import LoadedPivotField

        book["Data"].pivots[0].data_fields.append(LoadedPivotField("Units", "sum"))
        book.save(path)
    finally:
        book.close()

    workbook = _open(excel, path)
    try:
        pivot_table = _retry(lambda: workbook.Worksheets("Data").PivotTables(1))
        assert pivot_table.DataFields(2).Name == "Sum of Units"
        grid = _retry(lambda: pivot_table.TableRange2.Value2)
        assert grid[-1][-1] == pytest.approx(370)  # grand total of Units
    finally:
        _retry(lambda: workbook.Close(False))


def test_xlspy_edits_the_pivot_excel_wrote_and_excel_reads_it_back(tmp_path, excel):
    path = tmp_path / "excel.xlsx"
    book = excel.Workbooks.Add()
    try:
        sheet = book.Worksheets(1)
        sheet.Name = "Data"
        for row_index, row in enumerate(
            [
                ["Region", "Quarter", "Sales"],
                ["North", "Q1", 100],
                ["South", "Q1", 200],
                ["North", "Q2", 150],
            ],
            start=1,
        ):
            for column_index, value in enumerate(row, start=1):
                sheet.Cells(row_index, column_index).Value = value
        table = sheet.ListObjects.Add(1, sheet.Range("A1:C4"), None, 1)
        table.Name = "SalesTable"
        cache = book.PivotCaches().Add(1, "SalesTable")
        pivot_table = cache.CreatePivotTable(sheet.Range("A6"), "PivotExcel")
        pivot_table.PivotFields("Region").Orientation = 1
        field = pivot_table.PivotFields("Sales")
        field.Orientation = 4
        field.Position = 1
        pivot_table.DataFields(1).Function = -4157  # xlSum
        book.SaveAs(str(path), 51)
    finally:
        book.Close(False)

    workbook = load_workbook(path)
    try:
        pivot = workbook["Data"].pivots[0]
        assert pivot.name == "PivotExcel"
        pivot.data_fields[0].function = "average"
        pivot.data_fields[0].name = "Average Sales"
        workbook.save(path)
    finally:
        workbook.close()

    info = _pivot_grid(excel, path, "Data")
    assert info["function"] == -4106
    by_label = {row[0]: row[1] for row in info["values"] if row[0] is not None}
    assert by_label["North"] == pytest.approx(125.0)
    assert by_label["South"] == pytest.approx(200.0)


def _write_rows_xlsb(path, rows, ref, pivot):
    with XlsbWriter(path) as writer:
        writer.add_sheet("Data")
        writer.write_sheet(rows, tables=[ExcelTable("SalesTable", ref)], pivots=[pivot])


@pytest.mark.parametrize(
    "rows,ref,pivot_kwargs,address,grand",
    [
        (
            [["Region", "Flag", "Sales"], ["North", True, 10], ["North", False, 20], ["South", True, 30]],
            "A1:C4",
            {"rows": "Flag", "values": "Sales", "location": "A6"},
            "A6:B9",
            60,
        ),
        (
            [
                ["Mix", "Sales"],
                [1, 10],
                ["two", 20],
                [3, 30],
                [None, 40],
            ],
            "A1:B5",
            {"rows": "Mix", "values": "Sales", "location": "A7"},
            "A7:B12",
            100,
        ),
        (
            [
                ["When", "Sales"],
                [datetime.datetime(2024, 1, 1, 13, 30, 15), 1],
                [datetime.datetime(2024, 1, 2, 8, 0, 0), 2],
            ],
            "A1:B3",
            {"rows": "When", "values": "Sales", "location": "A5"},
            "A5:B8",
            3,
        ),
    ],
)
def test_excel_refreshes_an_xlsb_pivot_over_bool_mixed_and_datetime_fields(
    tmp_path, excel, rows, ref, pivot_kwargs, address, grand
):
    path = tmp_path / "types.xlsb"
    _write_rows_xlsb(path, rows, ref, PivotTable(source="SalesTable", **pivot_kwargs))
    actual_address, actual = _excel_range(excel, path, "Data")
    assert actual_address == address
    assert actual[-1][-1] == pytest.approx(grand)


_DATE_ROWS = [
    ["Region", "OrderDate", "Sales"],
    ["North", datetime.date(2024, 1, 5), 100],
    ["South", datetime.date(2024, 2, 10), 50],
    ["North", datetime.date(2024, 3, 15), 70],
]


def _write_date_book(path, writer):
    table = ExcelTable("SalesTable", "A1:C4")
    with writer(path) as w:
        w.add_sheet("Data")
        w.write_sheet(
            _DATE_ROWS,
            tables=[table],
            pivots=[PivotTable(source=table, rows="OrderDate", values="Sales", location="A6", name="PivotExcel")],
            pivot_slicers=[PivotSlicer("PivotExcel", "OrderDate", anchor="E2")],
            timelines=[Timeline("PivotExcel", "OrderDate", anchor="E12", name="OrderDateTimeline")],
        )
        w.add_sheet("Plain")
        w.write_sheet([["x"]])
    return path


@pytest.mark.parametrize(("writer", "extension"), WRITERS)
def test_excel_opens_after_its_pivot_with_slicers_is_removed(tmp_path, excel, writer, extension):
    path = _write_date_book(tmp_path / f"removed.{extension}", writer)
    book = load_workbook(path)
    try:
        book["Data"].pivots.pop(0)
        book.save(path)
    finally:
        book.close()
    workbook = _open(excel, path)
    try:
        assert workbook.Worksheets("Data").PivotTables().Count == 0
        assert workbook.SlicerCaches.Count == 0
    finally:
        _retry(lambda: workbook.Close(False))


@pytest.mark.parametrize(("writer", "extension"), WRITERS)
def test_excel_opens_after_a_sheet_with_slicers_is_removed(tmp_path, excel, writer, extension):
    path = _write_date_book(tmp_path / f"sheet-removed.{extension}", writer)
    book = load_workbook(path)
    try:
        book.remove(book["Data"])
        book.save(path)
    finally:
        book.close()
    workbook = _open(excel, path)
    try:
        assert workbook.Worksheets.Count == 1
        assert workbook.SlicerCaches.Count == 0
        assert workbook.Worksheets("Plain").PivotTables().Count == 0
    finally:
        _retry(lambda: workbook.Close(False))


@pytest.mark.parametrize(("writer", "extension"), WRITERS)
def test_excel_filters_the_pivot_with_an_edited_slicer_selection(tmp_path, excel, writer, extension):
    path = tmp_path / f"edited-selection.{extension}"
    table = ExcelTable("SalesTable", "A1:B5")
    rows = [["Region", "Sales"], ["North", 10], ["South", 20], ["East", 30], ["North", 40]]
    with writer(path) as w:
        w.add_sheet("Data")
        w.write_sheet(
            rows,
            tables=[table],
            pivots=[PivotTable(source=table, rows="Region", values="Sales", location="A7", name="PivotExcel")],
            pivot_slicers=[PivotSlicer("PivotExcel", "Region", anchor="D2")],
        )
    book = load_workbook(path)
    try:
        slicer = book["Data"].pivot_slicers[0]
        # Shared-cache order is first-seen: North(0), South(1), East(2).
        slicer.selected_items = (0,)
        book.save(path)
    finally:
        book.close()

    workbook = _open(excel, path)
    try:
        pivot_table = _retry(lambda: workbook.Worksheets("Data").PivotTables(1))
        _retry(lambda: pivot_table.RefreshTable())
        grid = _retry(lambda: pivot_table.TableRange2.Value2)
        labels = [row[0] for row in grid]
        assert "North" in labels
        assert "South" not in labels
        assert "East" not in labels
        by_label = {row[0]: row[1] for row in grid if row[0] is not None}
        assert by_label["North"] == pytest.approx(50)
    finally:
        _retry(lambda: workbook.Close(False))


@pytest.mark.parametrize(("writer", "extension"), WRITERS)
def test_excel_reads_a_renamed_loaded_slicer(tmp_path, excel, writer, extension):
    path = _write_date_book(tmp_path / f"renamed.{extension}", writer)
    book = load_workbook(path)
    try:
        book["Data"].pivot_slicers[0].name = "Dates"
        book["Data"].pivot_slicers[0].caption = "Pick a date"
        book.save(path)
    finally:
        book.close()
    workbook = _open(excel, path)
    try:
        slicer = _retry(lambda: workbook.SlicerCaches(1).Slicers(1))
        assert slicer.Name == "Dates"
        assert slicer.Caption == "Pick a date"
    finally:
        _retry(lambda: workbook.Close(False))


def test_excel_opens_the_workbook_after_its_pivot_is_removed(tmp_path, excel):
    path = tmp_path / "removed.xlsx"
    _write(path, {"rows": "Region", "values": "Sales"}, XlsxWriter)
    book = load_workbook(path)
    try:
        book["Data"].pivots.pop(0)
        book.save(path)
    finally:
        book.close()

    workbook = _open(excel, path)
    try:
        assert workbook.Worksheets("Data").PivotTables().Count == 0
        assert workbook.Worksheets("Data").Range("A1").Value == "Region"
        # The report cells went with the pivot.
        assert workbook.Worksheets("Data").Range("A12").Value is None
    finally:
        _retry(lambda: workbook.Close(False))
