"""Workbook.editability_report(): advisory preserved-only and read-only features."""

from __future__ import annotations

import io
import zipfile
from pathlib import Path

import pytest

from xlspy import EditabilityIssue, ExcelTable, PivotTable, PivotValue, Workbook, XlsxWriter, load_workbook

DATA = Path(__file__).parent / "data"


def _clean(path: Path) -> Path:
    with XlsxWriter(path) as writer:
        writer.add_sheet("Data")
        writer.write_sheet([["name", "value"], ["a", 1]])
    return path


def test_new_workbook_has_no_issues(tmp_path):
    workbook = Workbook()
    workbook.active["A1"] = 1
    try:
        assert workbook.editability_report() == []
    finally:
        workbook.close()
    loaded = load_workbook(_clean(tmp_path / "clean.xlsx"))
    try:
        assert loaded.editability_report() == []
    finally:
        loaded.close()


@pytest.mark.parametrize("name", ["external_ref.xlsx", "external_ref.xlsb"])
def test_external_links_are_reported_as_read_only(name):
    workbook = load_workbook(DATA / name)
    try:
        issues = workbook.editability_report()
    finally:
        workbook.close()
    [issue] = [item for item in issues if item.code == "readonly.external_link"]
    assert issue.sheet is None
    assert issue.object == "[1]"
    assert "ext.xlsx" in issue.message and "read-only" in issue.message
    assert "Alternative:" in issue.describe()
    assert issue.as_dict() == {
        "code": "readonly.external_link",
        "sheet": None,
        "object": "[1]",
        "message": issue.message,
        "alternative": issue.alternative,
    }


def test_unsupported_pivot_is_reported_with_sheet_and_reason(tmp_path):
    path = tmp_path / "book.xlsx"
    rows = [
        ["Region", "Quarter", "Sales", "Units"],
        ["North", "Q1", 100, 2],
        ["South", "Q1", 200, 3],
        ["North", "Q2", 150, 1],
        ["South", "Q2", 250, 4],
    ]
    table = ExcelTable("SalesTable", "A1:D5")
    with XlsxWriter(path) as writer:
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
    out = io.BytesIO()
    with zipfile.ZipFile(path) as source, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as target:
        for item in source.infolist():
            data = source.read(item.filename)
            if item.filename == "xl/pivotCache/pivotCacheDefinition1.xml":
                data = data.replace(b"<cacheField ", b'<cacheField formula="1" ', 1)
            target.writestr(item, data)
    path.write_bytes(out.getvalue())

    workbook = load_workbook(path)
    try:
        issues = workbook.editability_report()
        assert [issue.code for issue in issues] == ["preserved.pivot"]
        issue = issues[0]
        assert issue.sheet == "Data"
        assert issue.object == "PivotTable1"
        assert "calculated" in issue.message
        assert issue.describe().startswith("Data!PivotTable1: pivot 'PivotTable1'")
        # The report is advisory: an untouched save still succeeds.
        unchanged = tmp_path / "unchanged.xlsx"
        workbook.save(unchanged)
    finally:
        workbook.close()


def test_package_only_objects_and_scenarios_are_reported(tmp_path):
    source = _clean(tmp_path / "plain.xlsx")
    path = tmp_path / "preserved.xlsx"
    with zipfile.ZipFile(source) as zin, zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "xl/worksheets/sheet1.xml":
                data = data.replace(
                    b"</worksheet>",
                    b'<scenarios><scenario name="Base" count="1" locked="1" hidden="0" user="u">'
                    b'<inputCells r="B2" val="1"/></scenario></scenarios></worksheet>',
                )
            zout.writestr(item, data)
        zout.writestr("xl/embeddings/oleObject1.bin", b"ole")
        zout.writestr("xl/activeX/activeX1.bin", b"ax")

    workbook = load_workbook(path)
    try:
        issues = workbook.editability_report()
    finally:
        workbook.close()
    by_code = {issue.code: issue for issue in issues}
    assert {"preserved.embedding", "preserved.control", "preserved.scenarios"} <= set(by_code)
    assert by_code["preserved.scenarios"].sheet == "Data"
    assert by_code["preserved.scenarios"].object == "scenarios"


def test_issue_describe_and_dict():
    issue = EditabilityIssue(
        code="preserved.feature",
        message="feature is preserved",
        sheet="Data",
        object="thing",
        alternative="keep it",
    )
    assert issue.describe() == "Data!thing: feature is preserved Alternative: keep it"
    assert issue.as_dict()["code"] == "preserved.feature"
    assert EditabilityIssue(code="x", message="m", object="o").describe() == "o: m"
    assert EditabilityIssue(code="x", message="m", sheet="S").describe() == "S: m"
