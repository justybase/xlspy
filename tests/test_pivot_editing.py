"""Editing pivot tables loaded from an XLSX workbook: read, patch, remove."""

import datetime
import io
import zipfile

import pytest

from xlspy import (
    ExcelReader,
    ExcelTable,
    PivotSlicer,
    PivotTable,
    PivotValue,
    Timeline,
    UnsupportedFeatureError,
    XlsbUpdater,
    XlsbWriter,
    XlsxUpdater,
    XlsxWriter,
    load_workbook,
)

ROWS = [
    ["Region", "Quarter", "Sales", "Units"],
    ["North", "Q1", 100, 2],
    ["South", "Q1", 200, 3],
    ["North", "Q2", 150, 1],
    ["South", "Q2", 250, 4],
]


def make_pivot_book(path, *, location="A7", sheet=None, values=None):
    table = ExcelTable("SalesTable", "A1:D5")
    with XlsxWriter(path) as writer:
        writer.add_sheet("Data")
        writer.write_sheet(
            ROWS,
            tables=[table],
            pivots=[
                PivotTable(
                    source=table,
                    rows="Region",
                    columns="Quarter",
                    values=values or [PivotValue("Sales", "sum", number_format="#,##0")],
                    location=location,
                    sheet=sheet,
                )
            ],
        )
        if sheet:
            writer.add_sheet(sheet)
            writer.write_sheet([])
    return path


def pivot_parts(path):
    with zipfile.ZipFile(path) as archive:
        return [name for name in archive.namelist() if "pivot" in name]


def test_loaded_pivot_is_read_into_the_model(tmp_path):
    path = make_pivot_book(tmp_path / "book.xlsx")
    workbook = load_workbook(path)
    try:
        pivots = workbook["Data"].pivots
        assert len(pivots) == 1
        pivot = pivots[0]
        assert pivot.name == "PivotTable1"
        assert pivot.cache_id == 1
        assert pivot.row_fields == ("Region",)
        assert pivot.col_fields == ("Quarter",)
        assert pivot.page_fields == ()
        assert pivot.filters == ()
        assert [(d.field, d.function) for d in pivot.data_fields] == [("Sales", "sum")]
        assert pivot.data_fields[0].number_format == "#,##0"
        assert pivot.source_name == "SalesTable"
        assert pivot.supports_edit is True
        assert pivot.part == "xl/pivotTables/pivotTable1.xml"
    finally:
        workbook.close()


def test_noop_save_keeps_pivot_parts(tmp_path):
    path = make_pivot_book(tmp_path / "book.xlsx")
    before = {name: zipfile.ZipFile(path).read(name) for name in pivot_parts(path)}
    workbook = load_workbook(path)
    try:
        workbook["Data"]["F1"] = "note"
        workbook.save(path)
    finally:
        workbook.close()
    after = {name: zipfile.ZipFile(path).read(name) for name in pivot_parts(path)}
    assert after == before


def test_editing_aggregation_and_caption_rerenders_values(tmp_path):
    path = make_pivot_book(tmp_path / "book.xlsx")
    workbook = load_workbook(path)
    try:
        pivot = workbook["Data"].pivots[0]
        pivot.data_fields[0].function = "average"
        pivot.data_fields[0].name = "Average Sales"
        pivot.name = "PivotRenamed"
        pivot.style = "PivotStyleMedium9"
        workbook.save(path)
    finally:
        workbook.close()

    workbook = load_workbook(path)
    try:
        pivot = workbook["Data"].pivots[0]
        assert pivot.name == "PivotRenamed"
        assert pivot.style == "PivotStyleMedium9"
        assert pivot.data_fields[0].function == "average"
        assert pivot.data_fields[0].name == "Average Sales"
    finally:
        workbook.close()

    with ExcelReader(str(path)) as reader:
        rows = reader.read_all("Data")
    # Location A7 with one row + one column field and one value: the report
    # occupies rows 7-11 (1-based), North average total is (100+150)/2.
    assert rows[6][0] == "Average Sales"
    assert rows[8][3] == 125.0
    assert rows[10][1] == 150.0  # Grand Total Q1 average = (100+200)/2


def test_removing_a_pivot_deletes_its_parts_and_report(tmp_path):
    path = make_pivot_book(tmp_path / "book.xlsx")
    workbook = load_workbook(path)
    try:
        workbook["Data"].pivots.pop(0)
        workbook.save(path)
    finally:
        workbook.close()
    assert pivot_parts(path) == []
    workbook = load_workbook(path)
    try:
        assert workbook["Data"].pivots == []
        # The source table is untouched; the report cells are cleared.
        assert workbook["Data"]["A1"].value == "Region"
        assert workbook["Data"]["A7"].value is None
    finally:
        workbook.close()


def test_removing_the_sheet_holding_a_pivot_removes_both(tmp_path):
    # The pivot sits on Summary; removing Summary takes the pivot with it.
    path = make_pivot_book(tmp_path / "book.xlsx", sheet="Summary")
    workbook = load_workbook(path)
    try:
        workbook.remove(workbook["Summary"])
        workbook.save(path)
    finally:
        workbook.close()
    assert pivot_parts(path) == []
    workbook = load_workbook(path)
    try:
        assert workbook.sheetnames == ["Data"]
    finally:
        workbook.close()


SLICER_ROWS = [
    ["Region", "OrderDate", "Sales"],
    ["North", datetime.date(2024, 1, 5), 100],
    ["South", datetime.date(2024, 2, 10), 50],
    ["North", datetime.date(2024, 3, 15), 70],
]


def _slicer_book(path, writer):
    table = ExcelTable("SalesTable", "A1:C4")
    with writer(path) as w:
        w.add_sheet("Data")
        w.write_sheet(
            SLICER_ROWS,
            tables=[table],
            pivots=[PivotTable(source=table, rows="OrderDate", values="Sales", location="A6", name="PivotExcel")],
            pivot_slicers=[PivotSlicer("PivotExcel", "OrderDate", anchor="E2")],
            timelines=[Timeline("PivotExcel", "OrderDate", anchor="E12", name="OrderDateTimeline")],
        )
        w.add_sheet("Plain")
        w.write_sheet([["x"]])
    return path


def _assert_package_consistent(path):
    import posixpath
    import re

    with zipfile.ZipFile(path) as archive:
        names = archive.namelist()
        for name in names:
            if not name.endswith(".rels"):
                continue
            source = name.replace("_rels/", "")[: -len(".rels")]
            for target in re.findall(r'Target="([^"]+)"', archive.read(name).decode()):
                if target.startswith(("http", "#")):
                    continue
                resolved = (
                    target.lstrip("/")
                    if target.startswith("/")
                    else posixpath.normpath(posixpath.join(posixpath.dirname(source), target))
                )
                assert resolved in names, f"{name} points at missing {resolved}"
        overrides = re.findall(r'PartName="([^"]+)"', archive.read("[Content_Types].xml").decode())
        for override in overrides:
            assert override.lstrip("/") in names, f"override without part {override}"


def _lifecycle_leftovers(path):
    with zipfile.ZipFile(path) as archive:
        return [name for name in archive.namelist() if "slicer" in name or "timeline" in name or "pivot" in name]


@pytest.mark.parametrize(("writer", "extension"), [(XlsxWriter, "xlsx"), (XlsbWriter, "xlsb")])
def test_removing_a_pivot_removes_its_slicers_and_timelines(tmp_path, writer, extension):
    path = _slicer_book(tmp_path / f"book.{extension}", writer)
    workbook = load_workbook(path)
    try:
        workbook["Data"].pivots.pop(0)
        workbook.save(path)
        assert workbook["Data"].pivot_slicers == []
        assert workbook["Data"].timelines == []
    finally:
        workbook.close()
    assert _lifecycle_leftovers(path) == []
    _assert_package_consistent(path)
    with zipfile.ZipFile(path) as archive:
        workbook_part = "xl/workbook.xml" if extension == "xlsx" else "xl/workbook.bin"
        blob = archive.read(workbook_part)
        assert b"Slicer_OrderDate" not in blob
        assert b"Timeline_OrderDate" not in blob
    workbook = load_workbook(path)
    try:
        assert workbook["Data"].pivots == []
        assert workbook["Data"].pivot_slicers == []
        assert workbook["Data"].timelines == []
    finally:
        workbook.close()


@pytest.mark.parametrize(("writer", "extension"), [(XlsxWriter, "xlsx"), (XlsbWriter, "xlsb")])
def test_removing_a_sheet_removes_its_pivots_slicers_and_timelines(tmp_path, writer, extension):
    path = _slicer_book(tmp_path / f"book.{extension}", writer)
    workbook = load_workbook(path)
    try:
        workbook.remove(workbook["Data"])
        workbook.save(path)
    finally:
        workbook.close()
    assert _lifecycle_leftovers(path) == []
    _assert_package_consistent(path)
    workbook = load_workbook(path)
    try:
        assert workbook.sheetnames == ["Plain"]
    finally:
        workbook.close()


@pytest.mark.parametrize(
    ("writer", "updater", "extension"), [(XlsxWriter, XlsxUpdater, "xlsx"), (XlsbWriter, XlsbUpdater, "xlsb")]
)
def test_updater_removing_a_sheet_removes_its_pivots_and_slicers(tmp_path, writer, updater, extension):
    path = _slicer_book(tmp_path / f"book.{extension}", writer)
    out = tmp_path / f"out.{extension}"
    with updater(path) as upd:
        upd.remove_sheet("Data")
        upd.save(out)
    assert _lifecycle_leftovers(out) == []
    _assert_package_consistent(out)


@pytest.mark.parametrize(
    ("writer", "updater", "extension"), [(XlsxWriter, XlsxUpdater, "xlsx"), (XlsbWriter, XlsbUpdater, "xlsb")]
)
def test_updater_removing_a_source_sheet_is_refused(tmp_path, writer, updater, extension):
    path = tmp_path / f"source.{extension}"
    table = ExcelTable("SalesTable", "A1:C4")
    with writer(path) as w:
        w.add_sheet("Data")
        w.write_sheet(
            SLICER_ROWS,
            tables=[table],
            pivots=[PivotTable(source=table, rows="Region", values="Sales", location="A3", sheet="Summary")],
        )
        w.add_sheet("Summary")
        w.write_sheet([])
    with updater(path) as upd:
        with pytest.raises(UnsupportedFeatureError, match="source of pivot"):
            upd.remove_sheet("Data")
        assert upd.get_sheet_names() == ["Data", "Summary"]


def test_a_slicer_cache_shared_with_another_pivot_survives(tmp_path):
    # Hand-edit the slicer cache so it also drives PivotOther (as Excel does
    # when one slicer filters two pivots over the same cache).
    path = tmp_path / "shared.xlsx"
    table = ExcelTable("SalesTable", "A1:C4")
    with XlsxWriter(path) as w:
        w.add_sheet("Data")
        w.write_sheet(
            SLICER_ROWS,
            tables=[table],
            pivots=[
                PivotTable(source=table, rows="OrderDate", values="Sales", location="A6", name="PivotExcel"),
                PivotTable(source=table, rows="Region", values="Sales", location="A12", name="PivotOther"),
            ],
            pivot_slicers=[PivotSlicer("PivotExcel", "OrderDate", anchor="E2")],
        )
    with zipfile.ZipFile(path) as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}
    cache = parts["xl/slicerCaches/slicerCache1.xml"].decode()
    cache = cache.replace(
        'name="PivotExcel"/></pivotTables>',
        'name="PivotExcel"/><pivotTable tabId="1" name="PivotOther"/></pivotTables>',
    )
    parts["xl/slicerCaches/slicerCache1.xml"] = cache.encode()
    with zipfile.ZipFile(path, "w") as archive:
        for name, data in parts.items():
            archive.writestr(name, data)

    workbook = load_workbook(path)
    try:
        data_sheet = workbook["Data"]
        data_sheet.pivots[:] = [p for p in data_sheet.pivots if p.name != "PivotExcel"]
        workbook.save(path)
        assert len(workbook["Data"].pivot_slicers) == 1
    finally:
        workbook.close()
    _assert_package_consistent(path)
    with zipfile.ZipFile(path) as archive:
        cache_after = archive.read("xl/slicerCaches/slicerCache1.xml").decode()
    assert "PivotOther" in cache_after
    assert "PivotExcel" not in cache_after
    workbook = load_workbook(path)
    try:
        assert [p.name for p in workbook["Data"].pivots] == ["PivotOther"]
        assert len(workbook["Data"].pivot_slicers) == 1
    finally:
        workbook.close()


def test_removing_a_pivot_source_sheet_is_refused(tmp_path):
    # The pivot sits on Summary but reads the table on Data.
    path = make_pivot_book(tmp_path / "book.xlsx", location="A3", sheet="Summary")
    workbook = load_workbook(path)
    try:
        workbook.remove(workbook["Data"])
        with pytest.raises(UnsupportedFeatureError, match="source of pivot"):
            workbook.save(path)
    finally:
        workbook.close()


def test_editing_number_format(tmp_path):
    path = make_pivot_book(tmp_path / "book.xlsx")
    workbook = load_workbook(path)
    try:
        workbook["Data"].pivots[0].data_fields[0].number_format = "0.00"
        workbook.save(path)
    finally:
        workbook.close()
    workbook = load_workbook(path)
    try:
        assert workbook["Data"].pivots[0].data_fields[0].number_format == "0.00"
    finally:
        workbook.close()


def test_adding_a_value_field_rerenders(tmp_path):
    path = make_pivot_book(tmp_path / "book.xlsx")
    workbook = load_workbook(path)
    try:
        pivot = workbook["Data"].pivots[0]
        from xlspy import LoadedPivotField

        pivot.data_fields.append(LoadedPivotField("Units", "sum"))
        workbook.save(path)
    finally:
        workbook.close()
    workbook = load_workbook(path)
    try:
        fields = [(d.field, d.function) for d in workbook["Data"].pivots[0].data_fields]
        assert fields == [("Sales", "sum"), ("Units", "sum")]
        assert workbook["Data"].pivots[0].location == "A7:G12"
    finally:
        workbook.close()
    with ExcelReader(str(path)) as reader:
        rows = reader.read_all("Data")
    assert rows[9] == ["North", 100.0, 2.0, 150.0, 1.0, 250.0, 3.0]


def test_removing_a_value_field_rerenders(tmp_path):
    path = make_pivot_book(tmp_path / "book.xlsx", values=[PivotValue("Sales", "sum"), PivotValue("Units", "sum")])
    workbook = load_workbook(path)
    try:
        pivot = workbook["Data"].pivots[0]
        assert len(pivot.data_fields) == 2
        pivot.data_fields.pop(1)
        workbook.save(path)
    finally:
        workbook.close()
    workbook = load_workbook(path)
    try:
        assert [(d.field, d.function) for d in workbook["Data"].pivots[0].data_fields] == [("Sales", "sum")]
    finally:
        workbook.close()
    with ExcelReader(str(path)) as reader:
        rows = reader.read_all("Data")
    assert rows[8][1] == 100.0


def test_changing_field_count_on_a_wide_pivot_is_refused(tmp_path):
    path = tmp_path / "multi.xlsx"
    path.write_bytes(_fixture("multi.xlsx").read_bytes())
    workbook = load_workbook(path)
    try:
        pivot = workbook["Data"].pivots[0]
        pivot.data_fields.pop(0)
        with pytest.raises(UnsupportedFeatureError, match="value fields"):
            workbook.save(path)
    finally:
        workbook.close()


def test_unknown_aggregation_is_refused(tmp_path):
    path = make_pivot_book(tmp_path / "book.xlsx")
    workbook = load_workbook(path)
    try:
        workbook["Data"].pivots[0].data_fields[0].function = "product"
        with pytest.raises(ValueError, match="function must be one of"):
            workbook.save(path)
    finally:
        workbook.close()


def test_pivot_value_replacement_is_accepted(tmp_path):
    path = make_pivot_book(tmp_path / "book.xlsx")
    workbook = load_workbook(path)
    try:
        pivot = workbook["Data"].pivots[0]
        pivot.data_fields[0] = PivotValue("Units", "max", name="Max Units")
        workbook.save(path)
    finally:
        workbook.close()
    workbook = load_workbook(path)
    try:
        field = workbook["Data"].pivots[0].data_fields[0]
        assert (field.field, field.function, field.name) == ("Units", "max", "Max Units")
    finally:
        workbook.close()
    with ExcelReader(str(path)) as reader:
        rows = reader.read_all("Data")
    assert rows[8][1] == 2  # North Q1 max Units


def _patch_part(path, part, transform):
    """Rewrite ``part`` inside the zip at ``path`` with ``transform(bytes) -> bytes``."""
    out = io.BytesIO()
    with zipfile.ZipFile(path) as source, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as target:
        for item in source.infolist():
            data = source.read(item.filename)
            if item.filename == part:
                data = transform(data)
            target.writestr(item, data)
    path.write_bytes(out.getvalue())


def test_editing_source_data_rerenders_the_new_shape(tmp_path):
    path = make_pivot_book(tmp_path / "book.xlsx")
    workbook = load_workbook(path)
    try:
        # A new row item (East) changes the report's height at save.
        workbook["Data"]["A5"] = "East"
        pivot = workbook["Data"].pivots[0]
        pivot.data_fields[0].function = "average"
        workbook.save(path)
    finally:
        workbook.close()
    with ExcelReader(str(path)) as reader:
        rows = reader.read_all("Data")
    labels = [row[0] for row in rows[6:12]]
    assert labels[2] == "East"
    assert rows[11][0] == "Grand Total"
    assert rows[11][3] == 175.0  # all Sales averaged: 700/4


def test_style_is_inserted_when_the_definition_has_none(tmp_path):
    path = make_pivot_book(tmp_path / "book.xlsx")

    def drop_style(data):
        import re

        return re.sub(rb"<pivotTableStyleInfo[^>]*/>", b"", data, count=1)

    _patch_part(path, "xl/pivotTables/pivotTable1.xml", drop_style)
    workbook = load_workbook(path)
    try:
        pivot = workbook["Data"].pivots[0]
        assert pivot.style is None
        pivot.style = "PivotStyleMedium9"
        workbook.save(path)
    finally:
        workbook.close()
    workbook = load_workbook(path)
    try:
        assert workbook["Data"].pivots[0].style == "PivotStyleMedium9"
    finally:
        workbook.close()


def _range_source_book(path):
    make_pivot_book(path)

    def by_range(data):
        return data.replace(b'<worksheetSource name="SalesTable"/>', b'<worksheetSource sheet="Data" ref="A1:D5"/>')

    _patch_part(path, "xl/pivotCache/pivotCacheDefinition1.xml", by_range)
    return path


def test_pivot_with_a_range_source_rerenders(tmp_path):
    path = _range_source_book(tmp_path / "book.xlsx")
    workbook = load_workbook(path)
    try:
        pivot = workbook["Data"].pivots[0]
        assert pivot.source_sheet == "Data"
        assert pivot.source_ref == "A1:D5"
        pivot.data_fields[0].function = "average"
        workbook.save(path)
    finally:
        workbook.close()
    with ExcelReader(str(path)) as reader:
        rows = reader.read_all("Data")
    assert rows[8][3] == 125.0  # North total average


def test_renaming_a_range_source_sheet_updates_the_cache(tmp_path):
    path = _range_source_book(tmp_path / "book.xlsx")
    workbook = load_workbook(path)
    try:
        workbook["Data"].title = "Current"
        workbook.save(path)
    finally:
        workbook.close()
    with zipfile.ZipFile(path) as archive:
        cache = archive.read("xl/pivotCache/pivotCacheDefinition1.xml")
    assert b'sheet="Current"' in cache


def make_xlsb_pivot_book(path):
    table = ExcelTable("SalesTable", "A1:D5")
    with XlsbWriter(path) as writer:
        writer.add_sheet("Data")
        writer.write_sheet(
            ROWS,
            tables=[table],
            pivots=[
                PivotTable(
                    source=table,
                    rows="Region",
                    columns="Quarter",
                    values=[PivotValue("Sales", "average", number_format="#,##0")],
                    filters="Units",
                    location="A8",
                )
            ],
        )
    return path


def test_loaded_xlsb_pivot_is_read_into_the_model(tmp_path):
    path = make_xlsb_pivot_book(tmp_path / "book.xlsb")
    workbook = load_workbook(path)
    try:
        pivots = workbook["Data"].pivots
        assert len(pivots) == 1
        pivot = pivots[0]
        assert pivot.name == "PivotTable1"
        assert pivot.location == "A8:D12"
        assert pivot.row_fields == ("Region",)
        assert pivot.col_fields == ("Quarter",)
        assert pivot.page_fields == ("Units",)
        assert [(d.field, d.function, d.number_format) for d in pivot.data_fields] == [("Sales", "average", "#,##0")]
        assert pivot.source_name == "SalesTable"
        assert pivot.supports_edit is True
    finally:
        workbook.close()


def test_editing_an_xlsb_pivot_rerenders(tmp_path):
    path = make_xlsb_pivot_book(tmp_path / "book.xlsb")
    workbook = load_workbook(path)
    try:
        pivot = workbook["Data"].pivots[0]
        pivot.data_fields[0].function = "sum"
        pivot.data_fields[0].name = "Total Sales"
        workbook.save(path)
    finally:
        workbook.close()
    workbook = load_workbook(path)
    try:
        field = workbook["Data"].pivots[0].data_fields[0]
        assert (field.function, field.name) == ("sum", "Total Sales")
    finally:
        workbook.close()
    with ExcelReader(str(path)) as reader:
        rows = reader.read_all("Data")
    # Location A8: caption row now names the new total; North Q1 sums to 100.
    assert rows[9][1] == 100.0


def test_adding_a_value_field_to_an_xlsb_pivot_regenerates_its_layout(tmp_path):
    path = make_xlsb_pivot_book(tmp_path / "book.xlsb")
    with zipfile.ZipFile(path) as archive:
        before = archive.read("xl/pivotTables/pivotTable1.bin")
    workbook = load_workbook(path)
    try:
        from xlspy import LoadedPivotField

        workbook["Data"].pivots[0].data_fields.append(LoadedPivotField("Units", "sum"))
        workbook.save(path)
    finally:
        workbook.close()
    workbook = load_workbook(path)
    try:
        pivot = workbook["Data"].pivots[0]
        assert [(d.field, d.function) for d in pivot.data_fields] == [("Sales", "average"), ("Units", "sum")]
        assert pivot.location == "A8:G13"
        assert workbook["Data"]["C11"].value == 2.0  # North Q1: sum of Units, re-rendered
    finally:
        workbook.close()
    # Only the location and field sections were regenerated: the bytes before
    # the location record and from the style record on are untouched.
    from xlspy.biff_utils import iter_records

    with zipfile.ZipFile(path) as archive:
        after = archive.read("xl/pivotTables/pivotTable1.bin")

    def span(data, record_id):
        record = next(r for r in iter_records(data) if r.record_id == record_id)
        return record.header_start, data[record.data_end :]

    loc_before, _ = span(before, 0x13A)
    assert after[:loc_before] == before[:loc_before]
    _, tail_before = span(before, 0x201)
    _, tail_after = span(after, 0x201)
    assert tail_after == tail_before


def test_removing_a_value_field_from_an_xlsb_pivot(tmp_path):
    path = tmp_path / "book.xlsb"
    table = ExcelTable("SalesTable", "A1:D5")
    with XlsbWriter(path) as writer:
        writer.add_sheet("Data")
        writer.write_sheet(
            ROWS,
            tables=[table],
            pivots=[
                PivotTable(
                    source=table,
                    rows="Region",
                    values=[PivotValue("Sales", "sum"), PivotValue("Units", "sum")],
                    location="A7",
                )
            ],
        )
    workbook = load_workbook(path)
    try:
        pivot = workbook["Data"].pivots[0]
        assert [d.field for d in pivot.data_fields] == ["Sales", "Units"]
        pivot.data_fields.pop(1)
        workbook.save(path)
    finally:
        workbook.close()
    workbook = load_workbook(path)
    try:
        pivot = workbook["Data"].pivots[0]
        assert [(d.field, d.function) for d in pivot.data_fields] == [("Sales", "sum")]
        # One value field again: the two-column report fits the original shape.
        assert pivot.location == "A7:B10"
        assert workbook["Data"]["B8"].value == 250  # North total sales
    finally:
        workbook.close()


def test_adding_a_value_field_without_a_source_table_is_refused(tmp_path):
    # A pivot whose source sheet was removed from the model cannot be
    # re-rendered, so its layout cannot be regenerated: refuse before writing.
    path = tmp_path / "book.xlsb"
    table = ExcelTable("SalesTable", "A1:D5")
    with XlsbWriter(path) as writer:
        writer.add_sheet("Data")
        writer.write_sheet(
            ROWS,
            tables=[table],
            pivots=[PivotTable(source=table, rows="Region", values="Sales", location="A3", sheet="Summary")],
        )
        writer.add_sheet("Summary")
        writer.write_sheet([])
    before = path.read_bytes()
    workbook = load_workbook(path)
    try:
        from xlspy import LoadedPivotField

        workbook.remove(workbook["Data"])
        workbook["Summary"].pivots[0].data_fields.append(LoadedPivotField("Units", "sum"))
        with pytest.raises(UnsupportedFeatureError, match="compact"):
            workbook.save(path)
    finally:
        workbook.close()
    assert path.read_bytes() == before


def test_removing_an_xlsb_pivot_deletes_its_parts(tmp_path):
    path = make_xlsb_pivot_book(tmp_path / "book.xlsb")
    workbook = load_workbook(path)
    try:
        workbook["Data"].pivots.pop(0)
        workbook.save(path)
    finally:
        workbook.close()
    assert pivot_parts(path) == []
    workbook = load_workbook(path)
    try:
        assert workbook["Data"].pivots == []
        assert workbook["Data"]["A1"].value == "Region"
        assert workbook["Data"]["A8"].value is None  # report cleared, page row included
    finally:
        workbook.close()


def test_noop_xlsb_save_keeps_pivot_parts(tmp_path):
    path = make_xlsb_pivot_book(tmp_path / "book.xlsb")
    before = {name: zipfile.ZipFile(path).read(name) for name in pivot_parts(path)}
    assert before
    workbook = load_workbook(path)
    try:
        workbook["Data"]["F1"] = "note"
        workbook.save(path)
    finally:
        workbook.close()
    after = {name: zipfile.ZipFile(path).read(name) for name in pivot_parts(path)}
    assert after == before


FIXTURES = __file__.rsplit("tests", 1)[0] + "tests/data/pivot_fixtures"


def _fixture(name):
    import pathlib

    return pathlib.Path(FIXTURES) / name


def test_multi_field_pivot_rerenders_every_layout_row(tmp_path):
    path = tmp_path / "multi.xlsx"
    path.write_bytes(_fixture("multi.xlsx").read_bytes())
    workbook = load_workbook(path)
    try:
        pivot = workbook["Data"].pivots[0]
        assert pivot.row_fields == ("Region", "Product")
        assert [d.function for d in pivot.data_fields] == ["sum", "average"]
        pivot.data_fields[0].function = "average"
        workbook.save(path)
    finally:
        workbook.close()
    with ExcelReader(str(path)) as reader:
        rows = reader.read_all("Data")
    # North subtotal (Sales): Q1 averages North's two Q1 rows, overall 300/3.
    assert rows[13][3] == 75.0 and rows[13][5] == 100.0
    # Grand total (Sales) averages all five source rows.
    assert rows[21][5] == 114.0
    # The Units averages are untouched (North Coffee overall is (2+4)/2).
    assert rows[10][5] == 3.0


def test_hidden_items_are_excluded_from_totals(tmp_path):
    path = tmp_path / "hidden.xlsx"
    path.write_bytes(_fixture("hidden.xlsx").read_bytes())
    workbook = load_workbook(path)
    try:
        pivot = workbook["Data"].pivots[0]
        assert pivot._has_hidden_items
        pivot.data_fields[0].function = "average"
        workbook.save(path)
    finally:
        workbook.close()
    with ExcelReader(str(path)) as reader:
        rows = reader.read_all("Data")
    # Only North survives the filter: Q1 = (100+50)/2, grand = 300/3.
    assert rows[9][1] == 75.0
    assert rows[10][1] == 75.0 and rows[10][3] == 100.0


def test_page_field_pivot_definition_edit_saves_without_rerender(tmp_path):
    path = tmp_path / "page.xlsx"
    path.write_bytes(_fixture("page.xlsx").read_bytes())
    workbook = load_workbook(path)
    try:
        pivot = workbook["Data"].pivots[0]
        assert pivot.page_fields == ("Product",)
        pivot.data_fields[0].function = "average"
        workbook.save(path)
    finally:
        workbook.close()
    workbook = load_workbook(path)
    try:
        assert workbook["Data"].pivots[0].data_fields[0].function == "average"
    finally:
        workbook.close()


@pytest.mark.parametrize("fixture", ("wide-rows.xlsb", "wide-cols.xlsb", "data-on-rows.xlsb"))
def test_wide_xlsb_pivots_reject_field_count_changes(tmp_path, fixture):
    # Excel-authored wide layouts (tools/capture_xlsb.py --pivots): value
    # edits save through the stored grid, but adding/removing value fields
    # needs a re-render the compact feeder cannot produce for them.
    path = tmp_path / "wide.xlsb"
    path.write_bytes(_fixture(fixture).read_bytes())
    before = path.read_bytes()
    workbook = load_workbook(path)
    try:
        from xlspy import LoadedPivotField

        pivot = next(p for ws in workbook.worksheets if ws.pivots for p in ws.pivots)
        pivot.data_fields.append(LoadedPivotField("Quarter", "sum"))
        with pytest.raises(UnsupportedFeatureError, match="compact"):
            workbook.save(path)
    finally:
        workbook.close()
    assert path.read_bytes() == before


def test_data_on_rows_pivot_function_edit_still_rerenders(tmp_path):
    path = tmp_path / "rows.xlsb"
    path.write_bytes(_fixture("data-on-rows.xlsb").read_bytes())
    workbook = load_workbook(path)
    try:
        pivot = next(p for ws in workbook.worksheets if ws.pivots for p in ws.pivots)
        assert pivot._data_on_rows
        pivot.data_fields[0].function = "average"
        workbook.save(path)
    finally:
        workbook.close()
    with ExcelReader(str(path)) as reader:
        rows = reader.read_all("Summary")
    # East's Sales average ((900+1100)/2) replaces the sum at its rows line.
    assert rows[4][1] == 1000.0


def test_unsupported_pivot_is_preserved_and_edit_refused(tmp_path):
    # A pivot whose cache field carries a formula (calculated field) loads
    # read-only: an edit attempt is refused, a plain save keeps every part.
    path = make_pivot_book(tmp_path / "book.xlsx")
    buffer = io.BytesIO(path.read_bytes())
    # Rebuild the zip with a formula attribute injected into a cache field.
    import zipfile as _zip

    out = io.BytesIO()
    with _zip.ZipFile(buffer) as source, _zip.ZipFile(out, "w", _zip.ZIP_DEFLATED) as target:
        for item in source.infolist():
            data = source.read(item.filename)
            if item.filename == "xl/pivotCache/pivotCacheDefinition1.xml":
                data = data.replace(b"<cacheField ", b'<cacheField formula="1" ', 1)
            target.writestr(item, data)
    path.write_bytes(out.getvalue())

    workbook = load_workbook(path)
    try:
        pivot = workbook["Data"].pivots[0]
        assert pivot.supports_edit is False
        assert "calculated" in pivot.unsupported_reason
        pivot.data_fields[0].function = "average"
        with pytest.raises(UnsupportedFeatureError, match="cannot be edited"):
            workbook.save(path)
    finally:
        workbook.close()


@pytest.mark.parametrize(
    "part, old, new, needle",
    [
        (
            "xl/pivotCache/pivotCacheDefinition1.xml",
            b'<cacheField name="Region" numFmtId="0">',
            b'<cacheField name="Region" numFmtId="0"><fieldGroup base="0"/>',
            "grouped cache fields are not editable",
        ),
        (
            "xl/pivotTables/pivotTable1.xml",
            b'<pivotField axis="axisRow" showAll="0">',
            b'<pivotField axis="axisRow" showAll="0"><fieldGroup base="0"/>',
            "grouped pivot fields are not editable",
        ),
    ],
)
def test_grouped_xlsx_pivot_fields_are_read_only(tmp_path, part, old, new, needle):
    path = make_pivot_book(tmp_path / "book.xlsx")
    buffer = io.BytesIO(path.read_bytes())
    out = io.BytesIO()
    with zipfile.ZipFile(buffer) as source, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as target:
        for item in source.infolist():
            data = source.read(item.filename)
            if item.filename == part:
                assert old in data
                data = data.replace(old, new, 1)
            target.writestr(item, data)
    path.write_bytes(out.getvalue())

    workbook = load_workbook(path)
    try:
        pivot = workbook["Data"].pivots[0]
        assert pivot.supports_edit is False
        assert needle in (pivot.unsupported_reason or "")
        pivot.data_fields[0].function = "average"
        with pytest.raises(UnsupportedFeatureError, match="cannot be edited"):
            workbook.save(path)
    finally:
        workbook.close()


def _mutate_xlsb_pivot_data_field(path, *, offset, fmt, value):
    """Rewrite the pivotTable1.bin part with one SXDI DWORD replaced."""
    import struct

    from xlspy._xlsb_metadata import records
    from xlspy.biff_utils import build_record

    with zipfile.ZipFile(path) as archive:
        entries = [(item, archive.read(item.filename)) for item in archive.infolist()]
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as target:
        for item, data in entries:
            if item.filename == "xl/pivotTables/pivotTable1.bin":
                for record, payload in records(data):
                    if record.record_id == 0x125:
                        mutated = bytearray(payload)
                        struct.pack_into(fmt, mutated, offset, value)
                        data = (
                            data[: record.header_start]
                            + build_record(record.record_id, bytes(mutated))
                            + data[record.data_end :]
                        )
                        break
            target.writestr(item, data)
    path.write_bytes(out.getvalue())


@pytest.mark.parametrize(
    "offset,fmt,value,needle",
    [
        (4, "<I", 7, "aggregation"),  # a subtotal code xlspy cannot edit to or from
        (12, "<I", 1, "show values as"),  # the SXDI show-as/base DWORDs, rewritten as zero on edit
        (0, "<i", -1, "without a source column"),  # a data field with no source field
    ],
)
def test_unsupported_xlsb_pivot_is_preserved_and_edit_refused(tmp_path, offset, fmt, value, needle):
    # The XLSB reader applies the same editability refusals as the XLSX one:
    # the pivot loads preserved, an unrelated edit saves it untouched, and an
    # edit attempt is refused before anything is written.
    path = make_xlsb_pivot_book(tmp_path / "book.xlsb")
    _mutate_xlsb_pivot_data_field(path, offset=offset, fmt=fmt, value=value)
    with zipfile.ZipFile(path) as archive:
        part_before = archive.read("xl/pivotTables/pivotTable1.bin")

    workbook = load_workbook(path)
    try:
        pivot = workbook["Data"].pivots[0]
        assert pivot.supports_edit is False
        assert needle in pivot.unsupported_reason
        issues = workbook.editability_report()
        assert [issue.code for issue in issues] == ["preserved.pivot"]
        assert needle in issues[0].message
        workbook["Data"]["F1"] = "note"
        workbook.save(path)
    finally:
        workbook.close()
    with zipfile.ZipFile(path) as archive:
        assert archive.read("xl/pivotTables/pivotTable1.bin") == part_before

    before = path.read_bytes()
    workbook = load_workbook(path)
    try:
        pivot = workbook["Data"].pivots[0]
        pivot.data_fields[0].function = "sum"
        with pytest.raises(UnsupportedFeatureError, match="cannot be edited"):
            workbook.save(path)
    finally:
        workbook.close()
    assert path.read_bytes() == before


@pytest.mark.parametrize(
    "fixture, fields, needle",
    [
        ("calculated-field.xlsb", ["Sales", "Profit"], "calculated cache fields are not editable"),
        ("grouped-field.xlsb", ["Sales"], "grouped cache fields are not editable"),
    ],
)
def test_excel_xlsb_pivots_with_unsupported_cache_fields_are_read_only(tmp_path, fixture, fields, needle):
    # Excel-authored (tools/capture_xlsb.py --pivots pivot_calculated_field
    # pivot_grouped_field): the calculated cache field carries fLoadFmla and a
    # formula after its name; grouped fields carry BrtBeginPCDFGroup records.
    path = tmp_path / fixture
    path.write_bytes(_fixture(fixture).read_bytes())
    parts = pivot_parts(path)
    with zipfile.ZipFile(path) as archive:
        before = {name: archive.read(name) for name in parts}

    workbook = load_workbook(path)
    try:
        pivot = next(p for ws in workbook.worksheets if ws.pivots for p in ws.pivots)
        assert [entry.field for entry in pivot.data_fields] == fields
        assert pivot.supports_edit is False
        assert needle in (pivot.unsupported_reason or "")
        issues = workbook.editability_report()
        assert [issue.code for issue in issues] == ["preserved.pivot"]
        assert needle in issues[0].message
        workbook["Data"]["F1"] = "note"
        workbook.save(path)
    finally:
        workbook.close()
    with zipfile.ZipFile(path) as archive:
        assert {name: archive.read(name) for name in parts} == before

    before_bytes = path.read_bytes()
    workbook = load_workbook(path)
    try:
        pivot = next(p for ws in workbook.worksheets if ws.pivots for p in ws.pivots)
        pivot.data_fields[0].function = "average"
        with pytest.raises(UnsupportedFeatureError, match="cannot be edited"):
            workbook.save(path)
    finally:
        workbook.close()
    assert path.read_bytes() == before_bytes
