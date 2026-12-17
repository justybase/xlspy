"""Renaming and removing loaded XLSB tables alongside pivot tables."""

from __future__ import annotations

import pytest

from xlspy import ExcelTable, PivotTable, PivotValue, Slicer, UnsupportedFeatureError, XlsbWriter, load_workbook


def _book(path, *, other_table=True):
    rows = [
        ["Region", "Quarter", "Sales"],
        ["North", "Q1", 10],
        ["South", "Q1", 20],
        ["North", "Q2", 30],
        ["South", "Q2", 40],
    ]
    table = ExcelTable("SalesTable", "A1:C5")
    with XlsbWriter(path) as writer:
        writer.add_sheet("Data")
        writer.write_sheet(
            rows,
            tables=[table],
            pivots=[
                PivotTable(
                    source=table,
                    rows="Region",
                    columns="Quarter",
                    values=[PivotValue("Sales", "sum")],
                    location="A7",
                )
            ],
        )
        if other_table:
            writer.add_sheet("Other")
            writer.write_sheet([["name", "value"], ["a", 1]], tables=[ExcelTable("Second", "A1:B2")])
    return path


def _pivot_source(path):
    workbook = load_workbook(path)
    try:
        pivot = workbook["Data"].pivots[0]
        return pivot.source_name, [table.displayName for table in workbook["Data"].tables]
    finally:
        workbook.close()


def test_rename_table_updates_pivot_cache_source(tmp_path):
    source = _book(tmp_path / "source.xlsb")
    out = tmp_path / "renamed.xlsb"
    workbook = load_workbook(source)
    try:
        table = workbook["Data"].tables["SalesTable"]
        table.displayName = table.name = "Renamed"
        workbook.save(out)
    finally:
        workbook.close()
    assert _pivot_source(out) == ("Renamed", ["Renamed"])
    # The sheet part itself is rebuilt from the sheet data, not from a pivot
    # cache part that happened to be read along the way.
    reloaded = load_workbook(out)
    try:
        assert reloaded["Data"]["A1"].value == "Region"
        assert reloaded["Data"]["C2"].value == 10
    finally:
        reloaded.close()


def test_remove_unrelated_table_keeps_pivot(tmp_path):
    source = _book(tmp_path / "source.xlsb")
    out = tmp_path / "removed.xlsb"
    workbook = load_workbook(source)
    try:
        del workbook["Other"].tables["Second"]
        workbook.save(out)
    finally:
        workbook.close()
    assert _pivot_source(out) == ("SalesTable", ["SalesTable"])
    reloaded = load_workbook(out)
    try:
        assert list(reloaded["Other"].tables) == []
    finally:
        reloaded.close()


def test_remove_pivot_source_table_is_refused(tmp_path):
    source = _book(tmp_path / "source.xlsb")
    before = source.read_bytes()
    workbook = load_workbook(source)
    try:
        del workbook["Data"].tables["SalesTable"]
        with pytest.raises(UnsupportedFeatureError, match="source of a pivot"):
            workbook.save(source)
    finally:
        workbook.close()
    assert source.read_bytes() == before


def _slicer_book(path):
    rows = [["Region", "Quarter", "Sales"], ["North", "Q1", 10], ["South", "Q2", 20]]
    with XlsbWriter(path) as writer:
        writer.add_sheet("Data")
        writer.write_sheet(
            rows,
            tables=[ExcelTable("SalesTable", "A1:C3")],
            slicers=[Slicer(table="SalesTable", column="Region", anchor="E2")],
        )
        writer.add_sheet("Other")
        writer.write_sheet([["name", "value"], ["a", 1]], tables=[ExcelTable("Second", "A1:B2")])
    return path


def test_rename_table_with_slicer_is_allowed(tmp_path):
    source = _slicer_book(tmp_path / "source.xlsb")
    out = tmp_path / "renamed.xlsb"
    workbook = load_workbook(source)
    try:
        table = workbook["Data"].tables["SalesTable"]
        table.displayName = table.name = "Renamed"
        workbook.save(out)
    finally:
        workbook.close()
    reloaded = load_workbook(out)
    try:
        assert [table.displayName for table in reloaded["Data"].tables] == ["Renamed"]
    finally:
        reloaded.close()


def test_remove_unrelated_table_with_slicer_is_allowed(tmp_path):
    source = _slicer_book(tmp_path / "source.xlsb")
    out = tmp_path / "removed.xlsb"
    workbook = load_workbook(source)
    try:
        del workbook["Other"].tables["Second"]
        workbook.save(out)
    finally:
        workbook.close()
    reloaded = load_workbook(out)
    try:
        assert list(reloaded["Other"].tables) == []
        assert [table.displayName for table in reloaded["Data"].tables] == ["SalesTable"]
    finally:
        reloaded.close()


def test_remove_table_with_slicer_is_refused(tmp_path):
    source = _slicer_book(tmp_path / "source.xlsb")
    before = source.read_bytes()
    workbook = load_workbook(source)
    try:
        del workbook["Data"].tables["SalesTable"]
        with pytest.raises(UnsupportedFeatureError, match="source of a slicer cache"):
            workbook.save(source)
    finally:
        workbook.close()
    assert source.read_bytes() == before
