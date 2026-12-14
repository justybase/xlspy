"""Pivot slicers and timelines written by XlsxWriter."""

import datetime
import zipfile

import pytest

from xlspy import (
    ExcelTable,
    PivotSlicer,
    PivotTable,
    Timeline,
    XlsbWriter,
    XlsxWriter,
    load_workbook,
)

ROWS = [
    ["Region", "OrderDate", "Sales"],
    ["North", datetime.date(2024, 1, 5), 100],
    ["South", datetime.date(2024, 2, 10), 50],
    ["North", datetime.date(2024, 3, 15), 70],
]


def write_book(path, **kwargs):
    table = ExcelTable("SalesTable", "A1:C4")
    with XlsxWriter(path) as writer:
        writer.add_sheet("Data")
        writer.write_sheet(
            ROWS,
            tables=[table],
            pivots=[PivotTable(source=table, rows="OrderDate", values="Sales", location="A6", name="PivotExcel")],
            **kwargs,
        )
    return path


def parts(path):
    with zipfile.ZipFile(path) as archive:
        return {name: archive.read(name) for name in archive.namelist()}


def test_pivot_slicer_parts(tmp_path):
    path = write_book(tmp_path / "book.xlsx", pivot_slicers=[PivotSlicer("PivotExcel", "OrderDate", anchor="E2")])
    archive = parts(path)
    cache = archive["xl/slicerCaches/slicerCache1.xml"].decode()
    assert 'sourceName="OrderDate"' in cache
    assert '<pivotTable tabId="1" name="PivotExcel"/>' in cache
    assert cache.count('s="1"') == 3
    slicer = archive["xl/slicers/slicer1.xml"].decode()
    assert 'cache="Slicer_OrderDate"' in slicer
    workbook = archive["xl/workbook.xml"].decode()
    assert '<definedName name="Slicer_OrderDate">#N/A</definedName>' in workbook
    assert "{46BE6895-7355-4a93-B00E-2C351335B9C9}" in workbook  # the shared slicerCaches extension
    cache_def = archive["xl/pivotCache/pivotCacheDefinition1.xml"].decode()
    assert '<x14:pivotCacheDefinition pivotCacheId="' in cache_def
    sheet_rels = archive["xl/worksheets/_rels/sheet1.xml.rels"].decode()
    assert "../slicers/slicer1.xml" in sheet_rels


def test_timeline_parts_use_date_bounds(tmp_path):
    path = write_book(tmp_path / "book.xlsx", timelines=[Timeline("PivotExcel", "OrderDate", anchor="E2")])
    archive = parts(path)
    cache = archive["xl/timelineCaches/timelineCache1.xml"].decode()
    assert 'name="Timeline_OrderDate"' in cache
    assert 'bounds startDate="2024-01-01T00:00:00" endDate="2025-01-01T00:00:00"' in cache
    timeline = archive["xl/timelines/timeline1.xml"].decode()
    assert 'cache="Timeline_OrderDate"' in timeline
    workbook = archive["xl/workbook.xml"].decode()
    assert '<definedName name="Timeline_OrderDate">#N/A</definedName>' in workbook
    assert "{D0CA8CA8-9F24-4464-BF8E-62219DCF47F9}" in workbook


def test_date_cache_field_declares_its_dates(tmp_path):
    path = write_book(tmp_path / "book.xlsx")
    cache_def = parts(path)["xl/pivotCache/pivotCacheDefinition1.xml"].decode()
    assert 'containsDate="1"' in cache_def
    assert 'minDate="2024-01-05T00:00:00"' in cache_def
    assert 'maxDate="2024-03-16T00:00:00"' in cache_def


def write_xlsb_book(path, **kwargs):
    table = ExcelTable("SalesTable", "A1:C4")
    with XlsbWriter(path) as writer:
        writer.add_sheet("Data")
        writer.write_sheet(
            ROWS,
            tables=[table],
            pivots=[PivotTable(source=table, rows="OrderDate", values="Sales", location="A6", name="PivotExcel")],
            **kwargs,
        )
    return path


def test_xlsb_pivot_slicer_and_timeline_parts(tmp_path):
    path = write_xlsb_book(
        tmp_path / "book.xlsb",
        pivot_slicers=[PivotSlicer("PivotExcel", "OrderDate", anchor="E2")],
        timelines=[Timeline("PivotExcel", "OrderDate", anchor="E12", name="OrderDateTimeline")],
    )
    archive = parts(path)
    assert "xl/slicerCaches/slicerCache1.bin" in archive
    assert "xl/slicers/slicer1.bin" in archive
    assert archive["xl/timelineCaches/timelineCache1.xml"]
    assert b"Timeline_OrderDate" in archive["xl/timelines/timeline1.xml"]
    rels = archive["xl/worksheets/_rels/sheet1.bin.rels"].decode()
    assert "../slicers/slicer1.bin" in rels
    assert "../timelines/timeline1.xml" in rels
    # The pivot itself loads back with its date field.
    workbook = load_workbook(path)
    try:
        pivot = workbook["Data"].pivots[0]
        assert pivot.row_fields == ("OrderDate",)
        assert pivot.supports_edit is True
    finally:
        workbook.close()


def test_loaded_slicers_and_timelines_are_read(tmp_path):
    for make, name in ((write_book, "book.xlsx"), (write_xlsb_book, "book.xlsb")):
        path = make(
            tmp_path / name,
            pivot_slicers=[PivotSlicer("PivotExcel", "OrderDate", anchor="E2")],
            timelines=[Timeline("PivotExcel", "OrderDate", anchor="E12", name="OrderDateTimeline")],
        )
        workbook = load_workbook(path)
        try:
            sheet = workbook["Data"]
            assert len(sheet.pivot_slicers) == 1
            slicer = sheet.pivot_slicers[0]
            assert slicer.name == "OrderDate"
            assert slicer.cache_name == "Slicer_OrderDate"
            assert slicer.field == "OrderDate"
            assert slicer.pivot_name == "PivotExcel"
            assert slicer.selected_items == (0, 1, 2)
            assert slicer.caption == "OrderDate"
            # The package origins are recorded for lifecycle cleanup at save.
            assert slicer._cache_part and slicer._cache_part.startswith("xl/slicerCaches/")
            assert slicer._part.startswith("xl/slicers/")
            assert slicer._sheet_part.startswith("xl/worksheets/")
            assert slicer._drawing_part.startswith("xl/drawings/")
            assert slicer._anchor_name == "OrderDate"
            assert len(sheet.timelines) == 1
            timeline = sheet.timelines[0]
            assert timeline.name == "OrderDateTimeline"
            assert timeline._cache_part.startswith("xl/timelineCaches/")
            assert timeline._anchor_name == "OrderDateTimeline"
            assert timeline.caption == "OrderDate"
            assert timeline.start.isoformat() == "2024-01-01"
            assert timeline.end.isoformat() == "2025-01-01"
        finally:
            workbook.close()


def test_timeline_on_a_non_axis_date_column(tmp_path):
    # OrderDate is not in the pivot layout; the timeline still bounds it.
    table = ExcelTable("SalesTable", "A1:C4")
    with XlsxWriter(tmp_path / "book.xlsx") as writer:
        writer.add_sheet("Data")
        writer.write_sheet(
            ROWS,
            tables=[table],
            pivots=[PivotTable(source=table, rows="Region", values="Sales", location="A6", name="PivotExcel")],
            timelines=[Timeline("PivotExcel", "OrderDate", anchor="E2")],
        )
    cache = parts(tmp_path / "book.xlsx")["xl/timelineCaches/timelineCache1.xml"].decode()
    assert 'bounds startDate="2024-01-01T00:00:00" endDate="2025-01-01T00:00:00"' in cache


def test_slicer_on_an_auto_named_pivot(tmp_path):
    table = ExcelTable("SalesTable", "A1:C4")
    with XlsxWriter(tmp_path / "book.xlsx") as writer:
        writer.add_sheet("Data")
        writer.write_sheet(
            ROWS,
            tables=[table],
            pivots=[PivotTable(source=table, rows="Region", values="Sales", location="A6")],
            pivot_slicers=[PivotSlicer("PivotTable1", "Region", anchor="E2")],
        )
    cache = parts(tmp_path / "book.xlsx")["xl/slicerCaches/slicerCache1.xml"].decode()
    assert '<pivotTable tabId="1" name="PivotTable1"/>' in cache


def test_slicer_requires_a_named_pivot(tmp_path):
    with pytest.raises(ValueError, match="is not a pivot written to this sheet"):
        write_book(tmp_path / "book.xlsx", pivot_slicers=[PivotSlicer("Nope", "OrderDate")])


def test_slicer_field_must_be_a_pivot_field(tmp_path):
    with pytest.raises(ValueError, match="not a field of pivot"):
        write_book(tmp_path / "book.xlsx", pivot_slicers=[PivotSlicer("PivotExcel", "Region")])


def test_timeline_on_text_field_is_refused(tmp_path):
    # Region is not a pivot field here, but Sales is a value field: use a
    # pivot whose row field is text and a timeline on it.
    table = ExcelTable("SalesTable", "A1:C4")
    with pytest.raises(ValueError, match="holds non-dates"), XlsxWriter(tmp_path / "book.xlsx") as writer:
        writer.add_sheet("Data")
        writer.write_sheet(
            ROWS,
            tables=[table],
            pivots=[PivotTable(source=table, rows="Region", values="Sales", location="A6", name="PivotExcel")],
            timelines=[Timeline("PivotExcel", "Region", anchor="E2")],
        )


def test_duplicate_slicer_name_is_refused(tmp_path):
    with pytest.raises(ValueError, match="duplicate timeline name"):
        write_book(
            tmp_path / "book.xlsx",
            pivot_slicers=[PivotSlicer("PivotExcel", "OrderDate", anchor="E2")],
            timelines=[Timeline("PivotExcel", "OrderDate", anchor="E12")],
        )
