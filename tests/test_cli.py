"""The xlspy command line: inspect, sheets, validate and convert."""

import json

import pytest

from xlspy import Comment, ExcelReader, ThreadedComment, XlsbWriter, XlsxWriter, load_workbook
from xlspy.cli import main


def make_book(path, writer=XlsxWriter):
    thread = ThreadedComment("thread", "Jan")
    threaded = {"A2": thread} if writer is XlsxWriter else None
    with writer(path) as book:
        book.add_sheet("Data")
        book.write_sheet(
            [["header"], [1]],
            comments={"B1": Comment("note", "Ann")},
            threaded_comments=threaded,
            merges=["C1:D1"],
        )
        book.add_sheet("Other")
        book.write_sheet([["x"]])
    return path


def test_sheets(tmp_path, capsys):
    path = make_book(tmp_path / "book.xlsx")
    assert main(["sheets", str(path)]) == 0
    assert capsys.readouterr().out.split() == ["Data", "Other"]


def test_sheets_json(tmp_path, capsys):
    path = make_book(tmp_path / "book.xlsx")
    assert main(["sheets", str(path), "--json"]) == 0
    assert json.loads(capsys.readouterr().out) == ["Data", "Other"]


def test_inspect(tmp_path, capsys):
    path = make_book(tmp_path / "book.xlsx")
    assert main(["inspect", str(path)]) == 0
    out = capsys.readouterr().out
    assert "Path:" in out and "Data (2x4)" in out and "threaded_comments=1" in out


def test_inspect_json(tmp_path, capsys):
    path = make_book(tmp_path / "book.xlsx")
    assert main(["inspect", str(path), "--json"]) == 0
    info = json.loads(capsys.readouterr().out)
    assert info["format"] == "xlsx"
    assert [sheet["name"] for sheet in info["sheets"]] == ["Data", "Other"]
    data = info["sheets"][0]
    assert data["threaded_comments"] == 1
    assert data["merged_ranges"] == 1


def test_validate(tmp_path, capsys):
    path = make_book(tmp_path / "book.xlsb", writer=XlsbWriter)
    assert main(["validate", str(path)]) == 0
    assert capsys.readouterr().out.startswith("OK:")
    assert main(["validate", str(path), "--quick"]) == 0


def test_validate_bad_file(tmp_path, capsys):
    path = tmp_path / "broken.xlsx"
    path.write_bytes(b"not a zip")
    assert main(["validate", str(path)]) == 1
    assert "xlspy:" in capsys.readouterr().err


def test_validate_strict_reports_preserved_features(tmp_path, capsys):
    from pathlib import Path

    clean = make_book(tmp_path / "clean.xlsx")
    assert main(["validate", str(clean), "--strict"]) == 0
    assert capsys.readouterr().out.startswith("OK:")

    linked = Path(__file__).parent / "data" / "external_ref.xlsx"
    assert main(["validate", str(linked)]) == 0
    assert capsys.readouterr().out.startswith("OK:")
    assert main(["validate", str(linked), "--strict"]) == 1
    captured = capsys.readouterr()
    assert "WARN [readonly.external_link]" in captured.out
    assert "external link 1 (ext.xlsx)" in captured.out
    assert "STRICT:" in captured.err and "1 preserved or read-only feature" in captured.err


def test_convert_round_trip(tmp_path, capsys):
    source = make_book(tmp_path / "book.xlsx")
    binary = tmp_path / "book.xlsb"
    back = tmp_path / "back.xlsx"
    assert main(["convert", str(source), str(binary)]) == 0
    assert main(["convert", str(binary), str(back)]) == 0
    workbook = load_workbook(back)
    try:
        assert workbook["Data"]["A2"].value == 1
        assert workbook["Other"]["A1"].value == "x"
    finally:
        workbook.close()
    assert "Converted" in capsys.readouterr().out


def test_convert_rejects_bad_destination(tmp_path, capsys):
    source = make_book(tmp_path / "book.xlsx")
    assert main(["convert", str(source), str(tmp_path / "book.csv")]) == 1
    assert "unsupported destination" in capsys.readouterr().err
    assert main(["convert", str(source), str(source)]) == 1
    assert "same file" in capsys.readouterr().err


def _data_book(path):
    with XlsxWriter(path) as book:
        book.add_sheet("Data")
        book.write_sheet([["A", "B"], [1, "x"], [2, "y"]])
        book.add_sheet("Other")
        book.write_sheet([["z"]])
    return path


def test_extract_csv_to_file(tmp_path, capsys):
    source = _data_book(tmp_path / "book.xlsx")
    output = tmp_path / "out.csv"
    assert main(["extract", str(source), "--sheet", "Data", "-o", str(output)]) == 0
    lines = output.read_text(encoding="utf-8").splitlines()
    assert lines[0] == "A,B"
    assert lines[1].startswith("1")
    assert "Extracted 2 rows" in capsys.readouterr().err


def test_extract_jsonl_stdout(tmp_path, capsys):
    source = _data_book(tmp_path / "book.xlsx")
    assert main(["extract", str(source), "--sheet", "Data", "--format", "jsonl"]) == 0
    out = capsys.readouterr().out
    rows = [json.loads(line) for line in out.splitlines()]
    assert rows == [{"A": 1.0, "B": "x"}, {"A": 2.0, "B": "y"}]


def test_extract_requires_sheet_when_several(tmp_path, capsys):
    source = _data_book(tmp_path / "book.xlsx")
    assert main(["extract", str(source), "--format", "csv"]) == 1
    assert "several sheets" in capsys.readouterr().err


def test_extract_limit_and_no_header(tmp_path, capsys):
    source = _data_book(tmp_path / "book.xlsx")
    assert main(["extract", str(source), "--sheet", "Data", "--format", "jsonl", "--no-header", "--limit", "1"]) == 0
    out = capsys.readouterr().out
    assert json.loads(out) == ["A", "B"]


def test_extract_rejects_output_over_source(tmp_path, capsys):
    source = _data_book(tmp_path / "book.xlsx")
    assert main(["extract", str(source), "--sheet", "Data", "-o", str(source)]) == 1
    assert "same file" in capsys.readouterr().err


def test_diff_same_file(tmp_path, capsys):
    source = _data_book(tmp_path / "book.xlsx")
    assert main(["diff", str(source), str(source)]) == 0
    assert "0 difference" in capsys.readouterr().out


def test_diff_reports_cells(tmp_path, capsys):
    left = _data_book(tmp_path / "left.xlsx")
    with XlsxWriter(tmp_path / "right.xlsx") as book:
        book.add_sheet("Data")
        book.write_sheet([["A", "B"], [9, "x"], [2, "CHANGED"]])
        book.add_sheet("Other")
        book.write_sheet([["z"]])
    right = tmp_path / "right.xlsx"
    assert main(["diff", str(left), str(right), "--json"]) == 1
    payload = json.loads(capsys.readouterr().out)
    assert payload["differences"] == 2
    cells = {(entry["sheet"], entry["cell"]) for entry in payload["shown"]}
    assert cells == {("Data", "A2"), ("Data", "B3")}
    assert main(["diff", str(left), str(right)]) == 1
    out = capsys.readouterr().out
    assert "Data!A2" in out and "2 difference" in out


def test_diff_missing_sheet(tmp_path, capsys):
    left = _data_book(tmp_path / "left.xlsx")
    with XlsxWriter(tmp_path / "right.xlsx") as book:
        book.add_sheet("Data")
        book.write_sheet([["A", "B"], [1, "x"], [2, "y"]])
    assert main(["diff", str(left), str(tmp_path / "right.xlsx"), "--json"]) == 1
    payload = json.loads(capsys.readouterr().out)
    assert payload["differences"] == 1
    assert payload["shown"][0]["sheet"] == "Other"


def test_extract_json_array_and_sheet_index(tmp_path, capsys):
    source = _data_book(tmp_path / "book.xlsx")
    assert main(["extract", str(source), "--sheet-index", "1", "--format", "json"]) == 0
    assert json.loads(capsys.readouterr().out) == []  # one header row, no data rows


def test_extract_formulas(tmp_path, capsys):
    from xlspy import Formula

    path = tmp_path / "formulas.xlsx"
    with XlsxWriter(path) as book:
        book.add_sheet("Data")
        book.write_sheet([["A", "B"], [1, Formula("A2*2", value=2)]])
    assert main(["extract", str(path), "--format", "jsonl", "--formulas"]) == 0
    rows = [json.loads(line) for line in capsys.readouterr().out.splitlines()]
    assert rows[0]["B"] == "=A2*2"


def test_diff_sheet_and_max_diffs(tmp_path, capsys):
    left = _data_book(tmp_path / "left.xlsx")
    with XlsxWriter(tmp_path / "right.xlsx") as book:
        book.add_sheet("Data")
        book.write_sheet([["A", "B"], [9, "x"], [8, "y"]])
        book.add_sheet("Other")
        book.write_sheet([["z"]])
    right = tmp_path / "right.xlsx"
    assert main(["diff", str(left), str(right), "--sheet", "Data", "--max-diffs", "1"]) == 1
    out = capsys.readouterr().out
    assert "Data!A2" in out and "1 more difference" in out
    assert main(["diff", str(left), str(right), "--sheet", "Other"]) == 0


def test_extract_all_sheets(tmp_path, capsys):
    source = _data_book(tmp_path / "book.xlsx")
    out_dir = tmp_path / "out"
    assert main(["extract", str(source), "--all-sheets", "-o", str(out_dir)]) == 0
    assert sorted(p.name for p in out_dir.iterdir()) == ["Data.csv", "Other.csv"]
    assert (out_dir / "Other.csv").read_text(encoding="utf-8").strip() == "z"
    assert "Extracted" in capsys.readouterr().err


def test_extract_all_sheets_needs_a_directory(tmp_path, capsys):
    source = _data_book(tmp_path / "book.xlsx")
    assert main(["extract", str(source), "--all-sheets"]) == 1
    assert "directory" in capsys.readouterr().err


def test_replace_from_csv(tmp_path, capsys):
    source = _data_book(tmp_path / "book.xlsx")
    data = tmp_path / "data.csv"
    data.write_text("A,B\n9,x\n8,y\n", encoding="utf-8")
    output = tmp_path / "out.xlsx"
    assert main(["replace", str(source), "--sheet", "Data", "--from", str(data), "-o", str(output)]) == 0
    assert "Replaced Data" in capsys.readouterr().err
    with ExcelReader(str(output)) as reader:
        rows = reader.read_all("Data")
    assert rows[0] == ["A", "B"]
    assert rows[1][0] == "9" and rows[1][1] == "x"  # text preserved without --coerce
    # The source file is untouched without --in-place.
    with ExcelReader(str(source)) as reader:
        assert reader.read_all("Data")[1][0] == 1.0


def test_replace_coerces_types(tmp_path):
    source = _data_book(tmp_path / "book.xlsx")
    data = tmp_path / "data.csv"
    data.write_text("N,B,D\n42,true,2024-01-02\n3.5,false,\n", encoding="utf-8")
    assert main(["replace", str(source), "--sheet", "Data", "--from", str(data), "--coerce", "--in-place"]) == 0
    with ExcelReader(str(source)) as reader:
        rows = reader.read_all("Data")
    assert rows[1][0] == 42 and rows[1][1] is True
    assert rows[1][2].isoformat().startswith("2024-01-02")
    assert rows[2][0] == 3.5 and rows[2][2] is None


def test_replace_from_jsonl_objects(tmp_path):
    source = _data_book(tmp_path / "book.xlsx")
    data = tmp_path / "data.jsonl"
    data.write_text('{"A": 7, "B": "seven"}\n{"A": 8, "B": "eight"}\n', encoding="utf-8")
    output = tmp_path / "out.xlsb"
    assert main(["replace", str(source), "--sheet", "Data", "--from", str(data), "-o", str(output)]) == 0
    with ExcelReader(str(output)) as reader:
        rows = reader.read_all("Data")
    assert rows[0] == ["A", "B"]
    assert rows[1] == [7.0, "seven"]


def test_replace_requires_output(tmp_path, capsys):
    source = _data_book(tmp_path / "book.xlsx")
    data = tmp_path / "data.csv"
    data.write_text("A\n1\n", encoding="utf-8")
    with pytest.raises(SystemExit) as error:
        main(["replace", str(source), "--sheet", "Data", "--from", str(data)])
    assert error.value.code == 2


def test_convert_values_only(tmp_path, capsys):
    source = _data_book(tmp_path / "book.xlsx")
    output = tmp_path / "values.xlsb"
    assert main(["convert", str(source), str(output), "--values-only"]) == 0
    with ExcelReader(str(output)) as reader:
        assert reader.get_sheet_names() == ["Data", "Other"]
        assert reader.read_all("Data")[1][1] == "x"
    assert "values only" in capsys.readouterr().out


def test_missing_command_is_a_usage_error():
    with pytest.raises(SystemExit) as error:
        main([])
    assert error.value.code == 2
