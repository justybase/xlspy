"""Editing and removing loaded pivot slicers and timelines at save (XLSX and XLSB)."""

import datetime
import zipfile

import pytest

from xlspy import (
    ExcelTable,
    LoadedPivotSlicer,
    PivotSlicer,
    PivotTable,
    Timeline,
    UnsupportedFeatureError,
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
WRITERS = [(XlsxWriter, "xlsx"), (XlsbWriter, "xlsb")]


def make_book(path, writer):
    table = ExcelTable("SalesTable", "A1:C4")
    with writer(path) as w:
        w.add_sheet("Data")
        w.write_sheet(
            ROWS,
            tables=[table],
            pivots=[PivotTable(source=table, rows="OrderDate", values="Sales", location="A6", name="PivotExcel")],
            pivot_slicers=[PivotSlicer("PivotExcel", "OrderDate", anchor="E2")],
            timelines=[Timeline("PivotExcel", "OrderDate", anchor="E12", name="OrderDateTimeline")],
        )
    return path


def parts(path):
    with zipfile.ZipFile(path) as archive:
        return {name: archive.read(name) for name in archive.namelist()}


def workbook_blob(path):
    archive = parts(path)
    if "xl/workbook.xml" in archive:
        return archive["xl/workbook.xml"]
    return archive["xl/workbook.bin"]


def _name_in(blob, extension, name):
    return name.encode() in blob if extension == "xlsx" else name.encode("utf-16le") in blob


def load(path):
    workbook = load_workbook(path)
    try:
        return workbook
    finally:
        workbook.close()


@pytest.mark.parametrize(("writer", "extension"), WRITERS)
def test_slicer_selection_edit_is_saved(tmp_path, writer, extension):
    path = make_book(tmp_path / f"sel.{extension}", writer)
    workbook = load_workbook(path)
    try:
        slicer = workbook["Data"].pivot_slicers[0]
        assert slicer.selected_items == (0, 1, 2)
        slicer.selected_items = (0, 2)
        workbook.save(path)
    finally:
        workbook.close()
    workbook = load_workbook(path)
    try:
        assert workbook["Data"].pivot_slicers[0].selected_items == (0, 2)
    finally:
        workbook.close()


@pytest.mark.parametrize(("writer", "extension"), WRITERS)
def test_slicer_rename_and_caption_are_saved(tmp_path, writer, extension):
    path = make_book(tmp_path / f"ren.{extension}", writer)
    workbook = load_workbook(path)
    try:
        slicer = workbook["Data"].pivot_slicers[0]
        slicer.name = "Dates"
        slicer.caption = "Pick a date"
        timeline = workbook["Data"].timelines[0]
        timeline.name = "WhenTimeline"
        timeline.caption = "When"
        workbook.save(path)
    finally:
        workbook.close()
    workbook = load_workbook(path)
    try:
        slicer = workbook["Data"].pivot_slicers[0]
        assert (slicer.name, slicer.caption) == ("Dates", "Pick a date")
        timeline = workbook["Data"].timelines[0]
        assert (timeline.name, timeline.caption) == ("WhenTimeline", "When")
    finally:
        workbook.close()
    found = parts(path)
    drawing = next(data for name, data in found.items() if name.startswith("xl/drawings/drawing"))
    assert b'name="Dates"' in drawing
    assert b'name="WhenTimeline"' in drawing
    assert b'name="OrderDateTimeline"' not in drawing


@pytest.mark.parametrize(("writer", "extension"), WRITERS)
def test_timeline_bounds_edit_is_saved(tmp_path, writer, extension):
    path = make_book(tmp_path / f"bounds.{extension}", writer)
    workbook = load_workbook(path)
    try:
        timeline = workbook["Data"].timelines[0]
        timeline.start = datetime.date(2024, 2, 1)
        timeline.end = datetime.date(2024, 6, 30)
        workbook.save(path)
    finally:
        workbook.close()
    workbook = load_workbook(path)
    try:
        timeline = workbook["Data"].timelines[0]
        assert timeline.start.isoformat() == "2024-02-01"
        assert timeline.end.isoformat() == "2024-06-30"
    finally:
        workbook.close()


@pytest.mark.parametrize(("writer", "extension"), WRITERS)
def test_removing_a_slicer_removes_only_it(tmp_path, writer, extension):
    path = make_book(tmp_path / f"rm-slicer.{extension}", writer)
    workbook = load_workbook(path)
    try:
        workbook["Data"].pivot_slicers.pop(0)
        workbook.save(path)
    finally:
        workbook.close()
    found = parts(path)
    assert not [name for name in found if "slicerCache" in name]
    assert not [name for name in found if "/slicers/" in name]
    assert [name for name in found if "timelineCache" in name]
    blob = workbook_blob(path)
    assert not _name_in(blob, extension, "Slicer_OrderDate")
    assert _name_in(blob, extension, "Timeline_OrderDate")
    workbook = load_workbook(path)
    try:
        assert workbook["Data"].pivot_slicers == []
        assert len(workbook["Data"].timelines) == 1
    finally:
        workbook.close()


@pytest.mark.parametrize(("writer", "extension"), WRITERS)
def test_removing_a_timeline_removes_only_it(tmp_path, writer, extension):
    path = make_book(tmp_path / f"rm-timeline.{extension}", writer)
    workbook = load_workbook(path)
    try:
        workbook["Data"].timelines.pop(0)
        workbook.save(path)
    finally:
        workbook.close()
    found = parts(path)
    assert not [name for name in found if "timeline" in name]
    assert [name for name in found if "slicerCache" in name]
    blob = workbook_blob(path)
    assert not _name_in(blob, extension, "Timeline_OrderDate")
    assert _name_in(blob, extension, "Slicer_OrderDate")
    workbook = load_workbook(path)
    try:
        assert workbook["Data"].timelines == []
        assert len(workbook["Data"].pivot_slicers) == 1
    finally:
        workbook.close()


@pytest.mark.parametrize(("writer", "extension"), WRITERS)
def test_out_of_range_selection_is_refused_before_writing(tmp_path, writer, extension):
    path = make_book(tmp_path / f"bad.{extension}", writer)
    before = path.read_bytes()
    workbook = load_workbook(path)
    try:
        workbook["Data"].pivot_slicers[0].selected_items = (0, 99)
        with pytest.raises(ValueError, match="selects item 99"):
            workbook.save(path)
    finally:
        workbook.close()
    assert path.read_bytes() == before


@pytest.mark.parametrize(("writer", "extension"), WRITERS)
def test_changing_the_cache_is_refused(tmp_path, writer, extension):
    path = make_book(tmp_path / f"cache.{extension}", writer)
    before = path.read_bytes()
    workbook = load_workbook(path)
    try:
        workbook["Data"].pivot_slicers[0].cache_name = "OtherCache"
        with pytest.raises(UnsupportedFeatureError, match="cache"):
            workbook.save(path)
    finally:
        workbook.close()
    assert path.read_bytes() == before


@pytest.mark.parametrize(("writer", "extension"), WRITERS)
def test_adding_a_handmade_slicer_is_refused(tmp_path, writer, extension):
    path = make_book(tmp_path / f"new.{extension}", writer)
    workbook = load_workbook(path)
    try:
        workbook["Data"].pivot_slicers.append(
            LoadedPivotSlicer(
                name="New",
                cache_name="Slicer_New",
                field="OrderDate",
                pivot_name="PivotExcel",
            )
        )
        with pytest.raises(UnsupportedFeatureError, match="not loaded"):
            workbook.save(path)
    finally:
        workbook.close()


def test_noop_save_keeps_slicer_parts(tmp_path):
    for writer, extension in WRITERS:
        path = make_book(tmp_path / f"noop.{extension}", writer)
        before = {name: data for name, data in parts(path).items() if "slicer" in name or "timeline" in name}
        workbook = load_workbook(path)
        try:
            workbook["Data"]["H1"] = "note"
            workbook.save(path)
        finally:
            workbook.close()
        after = {name: data for name, data in parts(path).items() if "slicer" in name or "timeline" in name}
        assert after == before
