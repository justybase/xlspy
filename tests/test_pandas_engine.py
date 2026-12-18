"""The optional pandas engine: DataFrame.to_excel, pd.read_excel and ExcelFile.

The engine is opt-in through ``xlspy.register_pandas()`` (or importing
``xlspy.pandas_engine``); importing xlspy itself never imports pandas.
"""

from __future__ import annotations

import datetime
import inspect
import io
import os
import subprocess
import sys
from decimal import Decimal

import pytest

import xlspy
from xlspy import ExcelReader, F, Formula, Style, XlsbWriter, XlsxWriter, Workbook, load_workbook

pd = pytest.importorskip("pandas")


@pytest.fixture(autouse=True, scope="module")
def _register_engine():
    xlspy.register_pandas()


def _read_raw(path, sheet="Sheet1"):
    with ExcelReader(path) as reader:
        return reader.read_all(sheet)


# ── writer engine: DataFrame.to_excel / pd.ExcelWriter ─────────────────


@pytest.mark.parametrize("ext", ["xlsx", "xlsb"])
def test_writer_roundtrip_types_and_missing(tmp_path, ext):
    frame = pd.DataFrame(
        {
            "name": ["Alice", None, "Cara"],
            "age": [25, 30, 41],
            "score": [1.5, float("nan"), 3.0],
            "active": [True, False, True],
            "when": [
                pd.Timestamp("2024-01-15 10:30:45"),
                pd.NaT,
                pd.Timestamp("2024-03-01"),
            ],
            "day": [datetime.date(2024, 1, 2), None, datetime.date(2024, 1, 4)],
            "amount": [Decimal("3.14"), Decimal("2.50"), Decimal("10.00")],
            "big": [2**40, None, 1],
        },
        index=pd.Index([10, 20, 30], name="row"),
    )
    path = tmp_path / f"types.{ext}"
    frame.to_excel(path, engine="xlspy")

    rows = _read_raw(path)
    assert rows[0] == [
        "row",
        "name",
        "age",
        "score",
        "active",
        "when",
        "day",
        "amount",
        "big",
    ]
    assert rows[1][0] == 10
    assert rows[1][1] == "Alice"
    assert rows[1][2] == 25
    assert rows[1][3] == 1.5
    assert rows[1][4] is True
    assert rows[1][5] == datetime.datetime(2024, 1, 15, 10, 30, 45)
    assert rows[1][6] == datetime.datetime(2024, 1, 2, 0, 0)
    assert rows[1][7] == 3.14
    assert rows[1][8] == 2**40
    assert rows[2][1] is None
    assert rows[2][3] is None
    assert rows[2][5] is None
    assert rows[2][6] is None
    assert rows[2][7] == 2.5
    assert rows[2][8] is None
    assert rows[3][7] == 10.0

    with pd.ExcelFile(path, engine="xlspy") as workbook:
        assert workbook.sheet_names == ["Sheet1"]


@pytest.mark.parametrize("ext", ["xlsx", "xlsb"])
def test_writer_multiple_sheets_and_offsets(tmp_path, ext):
    first = pd.DataFrame({"a": [1, 2], "b": ["x", "y"]})
    second = pd.DataFrame({"c": [True, False]})
    offset = pd.DataFrame({"note": ["overlay"]})
    path = tmp_path / f"sheets.{ext}"
    with pd.ExcelWriter(path, engine="xlspy") as writer:
        first.to_excel(writer, sheet_name="First", index=False)
        second.to_excel(writer, sheet_name="Second", index=False)
        offset.to_excel(writer, sheet_name="First", startrow=4, startcol=3, index=False)
        assert isinstance(writer.book, XlsxWriter if ext == "xlsx" else XlsbWriter)
        assert list(writer.sheets) == ["First", "Second"]

    with ExcelReader(path) as reader:
        assert reader.get_sheet_names() == ["First", "Second"]
        assert reader.read_all("Second") == [["c"], [True], [False]]
    workbook = load_workbook(path)
    try:
        worksheet = workbook["First"]
        assert worksheet["A1"].value == "a"
        assert worksheet["B1"].value == "b"
        assert worksheet["D1"].value is None
        assert worksheet["A2"].value == 1
        assert worksheet["B2"].value == "x"
        assert worksheet["D5"].value == "note"
        assert worksheet["D6"].value == "overlay"
    finally:
        workbook.close()


@pytest.mark.parametrize("ext", ["xlsx", "xlsb"])
def test_writer_multiindex_headers_and_merges(tmp_path, ext):
    columns = pd.MultiIndex.from_arrays([["A", "A", "B"], ["x", "y", "z"]], names=["top", "sub"])
    index = pd.MultiIndex.from_tuples([("g", 1), ("h", 2)], names=["grp", "n"])
    frame = pd.DataFrame([[1, 2, 3], [4, 5, 6]], columns=columns, index=index)
    path = tmp_path / f"multi.{ext}"
    with pd.ExcelWriter(path, engine="xlspy") as writer:
        frame.to_excel(writer, merge_cells=True)

    with ExcelReader(path) as reader:
        rows = reader.read_all("Sheet1")
    assert rows[0] == [None, "top", "A", None, "B"]
    assert rows[1] == [None, "sub", "x", "y", "z"]
    assert rows[2] == ["grp", "n", None, None, None]

    if ext == "xlsx":
        import openpyxl

        worksheet = openpyxl.load_workbook(path).active
        assert sorted(str(cell_range) for cell_range in worksheet.merged_cells.ranges) == ["C1:D1"]

        oracle_path = tmp_path / "oracle.xlsx"
        with pd.ExcelWriter(oracle_path, engine="openpyxl") as writer:
            frame.to_excel(writer, merge_cells=True)
        oracle = openpyxl.load_workbook(oracle_path).active
        assert sorted(str(cell_range) for cell_range in oracle.merged_cells.ranges) == ["C1:D1"]

    back = pd.read_excel(path, engine="xlspy", header=[0, 1], index_col=[0, 1])
    assert back.shape == (2, 3)
    assert list(back.index.names) == ["grp", "n"]
    assert list(back.columns) == [("A", "x"), ("A", "y"), ("B", "z")]
    assert back.to_numpy().tolist() == [[1, 2, 3], [4, 5, 6]]


@pytest.mark.parametrize("ext", ["xlsx", "xlsb"])
def test_writer_freeze_panes(tmp_path, ext):
    frame = pd.DataFrame({"a": [1, 2, 3], "b": ["x", "y", "z"]})
    path = tmp_path / f"view.{ext}"
    with pd.ExcelWriter(path, engine="xlspy") as writer:
        frame.to_excel(writer, sheet_name="Data", index=False, freeze_panes=(1, 0))

    workbook = load_workbook(path)
    try:
        assert workbook["Data"].freeze_panes == "A2"
    finally:
        workbook.close()


@pytest.mark.skipif(
    "autofilter" not in inspect.signature(pd.DataFrame.to_excel).parameters,
    reason="DataFrame.to_excel gained autofilter in pandas 2.2",
)
@pytest.mark.parametrize("ext", ["xlsx", "xlsb"])
def test_writer_autofilter(tmp_path, ext):
    frame = pd.DataFrame({"a": [1, 2, 3], "b": ["x", "y", "z"]})
    path = tmp_path / f"view_filter.{ext}"
    with pd.ExcelWriter(path, engine="xlspy") as writer:
        frame.to_excel(writer, sheet_name="Data", index=False, autofilter=True)

    workbook = load_workbook(path)
    try:
        assert workbook["Data"].auto_filter.ref == "A1:B4"
    finally:
        workbook.close()


@pytest.mark.parametrize("ext", ["xlsx", "xlsb"])
def test_writer_styler_styles(tmp_path, ext):
    pytest.importorskip("jinja2")
    frame = pd.DataFrame({"a": [1, 2], "b": ["x", "y"]})
    path = tmp_path / f"styled.{ext}"
    styled = frame.style.set_properties(
        **{
            "number-format": "0.00",
            "background-color": "#ffff00",
            "font-weight": "bold",
            "color": "#ff0000",
            "text-align": "center",
            "border": "1px solid #000000",
        }
    )
    styled.to_excel(path, engine="xlspy", index=False)

    if ext == "xlsx":
        import openpyxl

        worksheet = openpyxl.load_workbook(path).active
        assert worksheet["A2"].number_format == "0.00"
        cell = worksheet["B2"]
        assert cell.font.bold is True
        assert cell.font.color.rgb == "FFFF0000"
        assert cell.fill.patternType == "solid"
        assert cell.fill.start_color.rgb == "FFFFFF00"
        assert cell.alignment.horizontal == "center"
        assert cell.border.left.style == "thin"
        assert cell.border.left.color.rgb == "FF000000"
        return

    workbook = load_workbook(path)
    try:
        worksheet = workbook["Sheet1"]
        assert worksheet["A2"].number_format == "0.00"
        cell = worksheet["B2"]
        assert cell.style.font.bold is True
        assert cell.style.font.color.rgb == "FFFF0000"
        assert cell.style.fill.fill_type == "solid"
        assert cell.style.fill.start_color.rgb == "FFFFFF00"
        assert cell.style.alignment.horizontal == "center"
        assert cell.style.border.left.style == "thin"
        assert cell.style.border.left.color.rgb == "FF000000"
    finally:
        workbook.close()


@pytest.mark.parametrize("ext", ["xlsx", "xlsb"])
def test_writer_na_rep_float_format_and_dates(tmp_path, ext):
    frame = pd.DataFrame(
        {
            "value": [1.2345, float("nan")],
            "when": pd.Series([pd.Timestamp("2024-05-06 07:08:09"), pd.NaT], dtype="datetime64[us]"),
            "label": [None, "ok"],
        }
    )
    path = tmp_path / f"options.{ext}"
    with pd.ExcelWriter(
        path,
        engine="xlspy",
        date_format="yyyy/mm/dd",
        datetime_format="yyyy/mm/dd hh:mm:ss",
    ) as writer:
        frame.to_excel(writer, na_rep="N/A", float_format="%.2f", index=False)

    rows = _read_raw(path)
    assert rows[0] == ["value", "when", "label"]
    assert rows[1][0] == 1.23
    assert rows[1][2] == "N/A"
    assert rows[2][0] == "N/A"
    assert rows[2][1] == "N/A"
    assert rows[2][2] == "ok"
    if ext == "xlsx":
        import openpyxl

        worksheet = openpyxl.load_workbook(path).active
        assert worksheet["B2"].number_format == "yyyy/mm/dd hh:mm:ss"


@pytest.mark.parametrize("ext", ["xlsx", "xlsb"])
def test_writer_bytesio_and_truncation(tmp_path, ext):
    frame = pd.DataFrame({"a": [1, 2], "b": ["x", "y"]})
    buffer = io.BytesIO(b"old bytes that are longer than the workbook" * 10)
    with pd.ExcelWriter(buffer, engine="xlspy", engine_kwargs={"format": ext, "use_shared_strings": False}) as writer:
        frame.to_excel(writer, index=False)
    data = buffer.getvalue()
    assert data.startswith(b"PK")
    assert b"old bytes" not in data
    buffer.seek(0)
    assert _read_raw(buffer) == [["a", "b"], [1, "x"], [2, "y"]]


def test_pandas_style_and_value_helpers():
    from xlspy.pandas_engine import (
        _pandas_cell_value,
        _pandas_freeze_ref,
        _pandas_style_from_excel,
        _pandas_styled_value,
    )

    style = {
        "font": {
            "name": "Arial",
            "size": 12,
            "bold": 1,
            "italic": True,
            "underline": "single",
            "strike": False,
            "color": {"rgb": "#ff0000"},
            "family": 2,
            "charset": 0,
            "scheme": "minor",
            "vertAlign": "superscript",
            "outline": 0,
            "shadow": 0,
            "condense": 0,
            "extend": 0,
        },
        "fill": {
            "patternType": "solid",
            "fgColor": {"rgb": "ffff00"},
            "bgColor": {"rgb": "0000ff"},
        },
        "border": {
            "left": {"style": "thin", "color": {"rgb": "000000"}},
            "right": "none",
            "top": {"style": "none"},
            "bottom": "double",
            "diagonal": {},
        },
        "alignment": {"horizontal": "center", "vertical": "top", "wrap_text": True, "indent": 1},
        "protection": {"locked": True, "hidden": False},
        "number_format": {"format_code": "0.00"},
    }
    converted = _pandas_style_from_excel(style)
    assert converted is not None
    assert converted.font is not None and converted.font.name == "Arial"
    assert converted.font.bold is True and converted.font.color is not None
    assert converted.font.color.rgb == "FFFF0000"
    assert converted.fill is not None and converted.fill.fill_type == "solid"
    assert converted.fill.start_color.rgb == "FFFFFF00"
    assert converted.fill.end_color.rgb == "FF0000FF"
    assert converted.border is not None and converted.border.left is not None
    assert converted.border.left.style == "thin" and converted.border.right is None
    assert converted.border.top is None and converted.border.bottom is not None
    assert converted.border.bottom.style == "double" and converted.border.diagonal is None
    assert converted.alignment is not None and converted.alignment.horizontal == "center"
    assert converted.protection is not None
    assert converted.protection.locked is True and converted.protection.hidden is False
    assert converted.number_format == "0.00"

    assert _pandas_style_from_excel("not a mapping") is None
    assert _pandas_style_from_excel({}) is None
    assert _pandas_style_from_excel({"number_format": ""}) is None
    assert _pandas_style_from_excel({"number_format": 123}) is None
    assert _pandas_style_from_excel({"font": "bad", "fill": "bad", "border": "bad"}) is None
    no_format = _pandas_style_from_excel(
        {
            "font": {"color": {"rgb": None}, "bold": "yes"},
            "fill": {"patternType": "none"},
            "border": {"left": "thin", "right": {"style": "none"}},
            "alignment": "bad",
            "protection": {"locked": "yes"},
            "number_format": {"format_code": ""},
        }
    )
    assert no_format is not None
    assert no_format.number_format is None
    assert no_format.font.bold is True
    assert no_format.border.left is not None
    assert no_format.border.right is None
    assert no_format.protection is None
    assert _pandas_style_from_excel({"fill": {"patternType": "none"}, "border": {"left": {}}}) is None

    assert _pandas_cell_value(None, "d", "dt") == (None, None)
    assert _pandas_cell_value(pd.NaT, "d", "dt") == (None, None)
    assert _pandas_cell_value(pd.NA, "d", "dt") == (None, None)
    assert _pandas_cell_value(float("nan"), "d", "dt") == (None, None)
    assert _pandas_cell_value("", "d", "dt") == (None, None)
    assert _pandas_cell_value("x", "d", "dt") == ("x", None)
    normalized, fmt = _pandas_cell_value(pd.Timestamp("2024-01-02T03:04:05"), "d", "dt")
    assert normalized == datetime.datetime(2024, 1, 2, 3, 4, 5) and fmt == "dt"
    assert _pandas_cell_value(datetime.date(2024, 1, 2), "d", "dt") == (datetime.date(2024, 1, 2), "d")

    cache = {}
    styled = _pandas_styled_value(datetime.date(2024, 1, 2), "yyyy", Style(bold=True), cache)
    assert isinstance(styled, tuple) and styled[1].number_format == "yyyy"
    assert len(cache) == 1
    styled_again = _pandas_styled_value(datetime.date(2024, 1, 3), "yyyy", Style(bold=True), cache)
    assert len(cache) == 1 and styled_again[1].number_format == "yyyy"
    plain = _pandas_styled_value("x", "0.00", None, cache)
    assert plain == ("x", "0.00")
    assert _pandas_styled_value("x", None, None, cache) == "x"
    with_number = _pandas_styled_value(1, "0.00", Style(number_format="0.0"), cache)
    assert with_number[1].number_format == "0.0"

    assert _pandas_freeze_ref((2, 3)) == "D3"
    with pytest.raises(ValueError, match="form"):
        _pandas_freeze_ref((1,))
    with pytest.raises(ValueError, match="non-negative"):
        _pandas_freeze_ref((-1, 0))


def test_apply_pandas_buffer_styles_merges_and_views():
    from xlspy.pandas_engine import XlspyExcelWriter, _PandasSheetBuffer

    workbook = Workbook()
    sheet = workbook.active
    sheet["A1"] = "old"
    buffer = _PandasSheetBuffer("Sheet")
    buffer.add_cell(0, 0, ("value", "0.00"))
    buffer.add_cell(0, 1, ("styled", Style(bold=True)))
    buffer.add_cell(1, 0, "plain")
    buffer.add_merge(1, 0, 1, 1)
    buffer.freeze_panes = "A2"
    buffer.auto_filter_ref = "A1:B2"
    XlspyExcelWriter._apply_buffer_to_sheet(None, sheet, buffer)
    assert sheet["A1"].value == "value"
    assert sheet["A1"].number_format == "0.00"
    assert sheet["B1"].value == "styled"
    assert sheet["B1"].style.bold is True
    assert sheet["A2"].value == "plain"
    assert "A2:B2" in [str(item) for item in sheet.merged_cell_ranges]
    assert sheet.freeze_panes == "A2"
    assert sheet.auto_filter.ref == "A1:B2"


def test_writer_save_failure_closes_handles(tmp_path, monkeypatch):
    path = tmp_path / "fail.xlsx"

    def fail_save(self, *args, **kwargs):
        raise RuntimeError("intentional save failure")

    monkeypatch.setattr(XlsxWriter, "save", fail_save)
    with pytest.raises(RuntimeError, match="intentional save failure"):
        with pd.ExcelWriter(path, engine="xlspy") as writer:
            pd.DataFrame({"a": [1]}).to_excel(writer, index=False)


@pytest.mark.parametrize("ext", ["xlsx", "xlsb"])
def test_writer_append_modes(tmp_path, ext):
    path = tmp_path / f"append.{ext}"
    pd.DataFrame({"a": [1, 2], "b": ["x", "y"]}).to_excel(path, engine="xlspy", index=False)

    with pd.ExcelWriter(path, engine="xlspy", mode="a") as writer:
        pd.DataFrame({"c": [3]}).to_excel(writer, sheet_name="New", index=False)
    with pd.ExcelWriter(path, engine="xlspy", mode="a", if_sheet_exists="overlay") as writer:
        pd.DataFrame({"z": [9]}).to_excel(
            writer, sheet_name="Sheet1", startrow=0, startcol=1, index=False, header=False
        )
    with ExcelReader(path) as reader:
        assert reader.get_sheet_names() == ["Sheet1", "New"]
        assert reader.read_all("Sheet1") == [["a", 9], [1, "x"], [2, "y"]]
        assert reader.read_all("New") == [["c"], [3]]

    with pytest.raises(ValueError, match="already exists"):
        with pd.ExcelWriter(path, engine="xlspy", mode="a") as writer:
            pd.DataFrame({"q": [1]}).to_excel(writer, sheet_name="Sheet1", index=False)

    with pd.ExcelWriter(path, engine="xlspy", mode="a", if_sheet_exists="replace") as writer:
        pd.DataFrame({"only": [7], "other": ["v"]}).to_excel(writer, sheet_name="Sheet1", index=False)
    with ExcelReader(path) as reader:
        assert reader.get_sheet_names() == ["Sheet1", "New"]
        assert reader.read_all("Sheet1") == [["only", "other"], [7, "v"]]

    with pd.ExcelWriter(path, engine="xlspy", mode="a", if_sheet_exists="new") as writer:
        pd.DataFrame({"extra": [5]}).to_excel(writer, sheet_name="Sheet1", index=False)
    with ExcelReader(path) as reader:
        names = reader.get_sheet_names()
        assert names[:2] == ["Sheet1", "New"]
        assert len(names) == 3
        assert reader.read_all(names[2]) == [["extra"], [5]]


@pytest.mark.parametrize("ext", ["xlsx", "xlsb"])
def test_writer_append_preserves_existing_sheet_and_supports_structure(tmp_path, ext):
    path = tmp_path / f"append_structure.{ext}"
    with pd.ExcelWriter(path, engine="xlspy") as writer:
        pd.DataFrame({"old": [1, 2]}).to_excel(writer, sheet_name="Existing", index=False, freeze_panes=(1, 0))
    with pd.ExcelWriter(path, engine="xlspy", mode="a") as writer:
        columns = pd.MultiIndex.from_arrays([["A", "A"], ["x", "y"]], names=["top", "sub"])
        pd.DataFrame([[1, 2]], columns=columns).to_excel(
            writer, sheet_name="Structured", merge_cells=True, freeze_panes=(2, 0)
        )
        pd.DataFrame({"new": [3]}).to_excel(writer, sheet_name="Extra", index=False)

    workbook = load_workbook(path)
    try:
        assert workbook.sheetnames == ["Existing", "Structured", "Extra"]
        assert workbook["Existing"].freeze_panes == "A2"
        assert sorted(str(item) for item in workbook["Structured"].merged_cell_ranges) == ["B1:C1"]
        assert workbook["Structured"].freeze_panes == "A3"
        assert workbook["Existing"]["A1"].value == "old"
        assert workbook["Existing"]["A2"].value == 1
    finally:
        workbook.close()


@pytest.mark.parametrize("ext", ["xlsx", "xlsb"])
def test_writer_append_bytesio_and_single_sheet_replace(tmp_path, ext):
    from xlspy import ExcelTable

    buffer = io.BytesIO()
    writer_cls = XlsxWriter if ext == "xlsx" else XlsbWriter
    with writer_cls(buffer) as writer:
        writer.add_sheet("Only")
        writer.write_sheet([["keep"], [1]], tables=[ExcelTable("KeepTable", "A1:A2")])
    with pd.ExcelWriter(buffer, engine="xlspy", mode="a", engine_kwargs={"format": ext}) as writer:
        pd.DataFrame({"extra": [2]}).to_excel(writer, sheet_name="Added", index=False)
    buffer.seek(0)
    with ExcelReader(buffer) as reader:
        assert reader.get_sheet_names() == ["Only", "Added"]
        assert reader.read_all("Only") == [["keep"], [1]]
        assert reader.read_all("Added") == [["extra"], [2]]
    buffer.seek(0)
    workbook = load_workbook(buffer)
    try:
        assert [table.display_name for table in workbook["Only"].tables] == ["KeepTable"]
    finally:
        workbook.close()

    path = tmp_path / f"single.{ext}"
    pd.DataFrame({"keep": [1]}).to_excel(path, engine="xlspy", index=False)
    with pd.ExcelWriter(path, engine="xlspy", mode="a", if_sheet_exists="replace") as writer:
        pd.DataFrame({"fresh": [2]}).to_excel(writer, sheet_name="Sheet1", index=False)
    assert _read_raw(path) == [["fresh"], [2]]


@pytest.mark.parametrize("ext", ["xlsx", "xlsb"])
def test_writer_engine_errors(tmp_path, ext):
    path = tmp_path / f"book.{ext}"
    frame = pd.DataFrame({"a": [1]})
    with pytest.raises(ValueError, match="mode"):
        pd.ExcelWriter(path, engine="xlspy", mode="r")
    with pytest.raises(TypeError, match="not supported in append mode"):
        pd.ExcelWriter(path, engine="xlspy", mode="a", engine_kwargs={"use_shared_strings": False})
    bad = tmp_path / "book.xlsm"
    with pytest.raises(ValueError, match="Invalid extension"):
        frame.to_excel(bad, engine="xlspy")
    with pytest.raises(ValueError, match="does not match"):
        frame.to_excel(path, engine="xlspy", engine_kwargs={"format": "xlsb" if ext == "xlsx" else "xlsx"})
    with pytest.raises(TypeError, match="unexpected keyword"):
        frame.to_excel(path, engine="xlspy", engine_kwargs={"bogus_option": 1})
    with pytest.raises(ValueError, match="format must be"):
        frame.to_excel(io.BytesIO(), engine="xlspy", engine_kwargs={"format": "xls"})


def test_writer_xlsx_is_readable_by_pandas_openpyxl(tmp_path):
    frame = pd.DataFrame(
        {
            "name": ["Ada", "Lin"],
            "count": [3, 7],
            "when": pd.Series([pd.Timestamp("2024-02-03"), pd.NaT], dtype="datetime64[us]"),
            "active": [True, False],
        }
    )
    path = tmp_path / "oracle.xlsx"
    frame.to_excel(path, engine="xlspy", index=False)
    actual = pd.read_excel(path, engine="openpyxl")
    expected = frame.copy()
    actual["when"] = pd.to_datetime(actual["when"]).astype("datetime64[ns]")
    expected["when"] = pd.to_datetime(expected["when"]).astype("datetime64[ns]")
    pd.testing.assert_frame_equal(actual, expected, check_dtype=False)


# ── reader engine: pd.read_excel / ExcelFile ────────────────────────────


@pytest.mark.parametrize("ext", ["xlsx", "xlsb"])
def test_reader_basic_and_dates(tmp_path, ext):
    rows = [
        ["name", "age", "when", "active"],
        ["Alice", 25, (datetime.datetime(2024, 1, 15, 8, 30), F.DATETIME_SHORT), True],
        ["Bob", None, None, False],
    ]
    writer_cls = XlsxWriter if ext == "xlsx" else XlsbWriter
    path = tmp_path / f"read.{ext}"
    with writer_cls(path) as writer:
        writer.add_sheet("Data")
        writer.write_sheet(rows)
        writer.add_sheet("Other")
        writer.write_sheet([["x"], [1], [2]])

    frame = pd.read_excel(path, engine="xlspy")
    assert list(frame.columns) == ["name", "age", "when", "active"]
    assert frame["name"].tolist() == ["Alice", "Bob"]
    assert frame["age"].isna().tolist() == [False, True]
    assert float(frame["age"][0]) == 25.0
    assert frame["when"][0] == pd.Timestamp("2024-01-15 08:30:00")
    assert pd.isna(frame["when"][1])
    assert frame["active"].tolist() == [True, False]

    frames = pd.read_excel(path, engine="xlspy", sheet_name=None)
    assert list(frames) == ["Data", "Other"]
    assert frames["Other"]["x"].tolist() == [1, 2]

    selected = pd.read_excel(path, engine="xlspy", sheet_name=["Data", "Other"])
    assert list(selected) == ["Data", "Other"]


@pytest.mark.parametrize("ext", ["xlsx", "xlsb"])
def test_reader_pandas_options(tmp_path, ext):
    frame = pd.DataFrame(
        {
            "group": ["a", "a", "b"],
            "value": [1, 2, 3],
            "when": pd.Series(
                [pd.Timestamp("2024-01-01"), pd.Timestamp("2024-01-02"), pd.Timestamp("2024-01-03")],
                dtype="datetime64[us]",
            ),
        }
    )
    path = tmp_path / f"opts.{ext}"
    frame.to_excel(path, engine="xlspy", index=False)

    subset = pd.read_excel(
        path,
        engine="xlspy",
        usecols=["group", "value"],
        nrows=2,
        na_values={"group": ["a"]},
        dtype={"value": "int64"},
    )
    assert subset.shape == (2, 2)
    assert subset["value"].dtype == "int64"
    assert subset["group"].isna().all()

    indexed = pd.read_excel(path, engine="xlspy", index_col="group")
    assert list(indexed.index) == ["a", "a", "b"]

    typed = pd.read_excel(path, engine="xlspy", dtype_backend="numpy_nullable")
    assert str(typed["value"].dtype) == "Int64"

    skipped = pd.read_excel(path, engine="xlspy", skiprows=1, header=0)
    assert list(skipped.columns) == ["a", 1, pd.Timestamp("2024-01-01")]


def test_reader_engine_kwargs_and_formula_text(tmp_path):
    path = tmp_path / "formula.xlsx"
    with XlsxWriter(path) as writer:
        writer.add_sheet("Data")
        writer.write_sheet([["x"], [Formula("=1+2")]])

    formulas = pd.read_excel(path, engine="xlspy", engine_kwargs={"data_only": False})
    assert formulas["x"].tolist() == ["=1+2"]

    with pytest.raises(TypeError, match="unexpected xlspy reader option"):
        pd.read_excel(path, engine="xlspy", engine_kwargs={"bogus": 1})
    with pytest.raises(TypeError, match="data_only"):
        pd.read_excel(path, engine="xlspy", engine_kwargs={"data_only": "yes"})
    with pytest.raises(ValueError, match="errors"):
        pd.read_excel(path, engine="xlspy", engine_kwargs={"errors": "bad"})


def test_reader_matches_openpyxl_on_same_xlsx(tmp_path):
    rows = [
        ["name", "age", "when"],
        ["Alice", 25, (datetime.datetime(2024, 1, 15, 8, 30), F.DATETIME_SHORT)],
        ["Bob", None, (datetime.datetime(2024, 2, 3, 0, 0), F.DATETIME_SHORT)],
    ]
    path = tmp_path / "same.xlsx"
    with XlsxWriter(path) as writer:
        writer.add_sheet("Data")
        writer.write_sheet(rows)

    expected = pd.read_excel(path, engine="openpyxl")
    actual = pd.read_excel(path, engine="xlspy")
    pd.testing.assert_frame_equal(actual, expected, check_dtype=False)


def test_reader_xlsb_dates_come_back_as_timestamps(tmp_path):
    path = tmp_path / "date.xlsb"
    with XlsbWriter(path) as writer:
        writer.add_sheet("Data")
        writer.write_sheet([["when"], [(datetime.datetime(2024, 6, 1, 12, 34, 56), F.DATETIME_SHORT)]])
    frame = pd.read_excel(path, engine="xlspy")
    assert frame["when"].tolist() == [pd.Timestamp("2024-06-01 12:34:56")]


# ── registration and lazy imports ───────────────────────────────────────


def test_register_is_idempotent_and_lazy():
    xlspy.register_pandas()
    xlspy.register_pandas()
    assert xlspy.pandas_engine.register_pandas_engine() is None


def test_register_pandas_imports_pandas_only_when_called():
    code = (
        "import sys; import xlspy; "
        "assert 'pandas' not in sys.modules; "
        "xlspy.register_pandas(); "
        "assert 'pandas' in sys.modules; "
        "import pandas as pd; import io; "
        "pd.DataFrame({'a': [1]}).to_excel(io.BytesIO(), engine='xlspy'); "
        "print('ok')"
    )
    env = dict(os.environ)
    env["PYTHONPATH"] = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "src"))
    result = subprocess.run([sys.executable, "-c", code], capture_output=True, text=True, env=env)
    assert result.returncode == 0, result.stderr
    assert result.stdout.strip() == "ok"
