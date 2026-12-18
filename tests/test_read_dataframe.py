"""read_dataframe: streaming a worksheet into pandas or polars."""

import datetime

import pytest

from xlspy import ExcelReader, XlsbWriter, XlsxWriter, iter_dataframes, read_dataframe

pandas = pytest.importorskip("pandas")
polars = pytest.importorskip("polars")

ROWS = [
    ["name", "age", "when"],
    ["Alice", 25, datetime.date(2026, 1, 2)],
    ["Bob", 30, datetime.date(2026, 2, 3)],
]


def make_book(path, rows=ROWS, writer=XlsxWriter):
    with writer(path) as book:
        book.add_sheet("Data")
        book.write_sheet(rows)
        book.add_sheet("Other")
        book.write_sheet([["x"], [1]])
    return path


@pytest.mark.parametrize("engine", ["pandas", "polars"])
def test_basic_frame(tmp_path, engine):
    path = make_book(tmp_path / "data.xlsx")
    frame = read_dataframe(path, engine=engine)
    assert frame.shape == (2, 3)
    assert list(frame.columns) == ["name", "age", "when"]
    assert frame["name"][0] == "Alice"
    assert float(frame["age"][1]) == 30.0


@pytest.mark.parametrize("engine", ["pandas", "polars"])
def test_xlsb(tmp_path, engine):
    path = make_book(tmp_path / "data.xlsb", writer=XlsbWriter)
    frame = read_dataframe(path, engine=engine)
    assert frame.shape == (2, 3)


def test_sheet_name_and_index(tmp_path):
    path = make_book(tmp_path / "data.xlsx")
    assert read_dataframe(path, "Other", engine="pandas").shape == (1, 1)
    assert read_dataframe(path, 1, engine="pandas").shape == (1, 1)
    assert set(read_dataframe(path, None, engine="pandas")) == {"Data", "Other"}


def test_header_false_and_supplied(tmp_path):
    path = make_book(tmp_path / "data.xlsx")
    frame = read_dataframe(path, header=False, engine="pandas")
    assert list(frame.columns) == ["column_0", "column_1", "column_2"]
    assert frame.shape == (3, 3)

    frame = read_dataframe(path, header=["a", "b", "c"], engine="pandas")
    assert list(frame.columns) == ["a", "b", "c"]
    assert frame.shape == (3, 3)


def test_usecols_by_name_and_index(tmp_path):
    path = make_book(tmp_path / "data.xlsx")
    assert list(read_dataframe(path, usecols=["age"], engine="pandas").columns) == ["age"]
    assert list(read_dataframe(path, usecols=[2, 0], engine="pandas").columns) == ["when", "name"]
    with pytest.raises(ValueError, match="not found"):
        read_dataframe(path, usecols=["missing"], engine="pandas")
    with pytest.raises(ValueError, match="out of range"):
        read_dataframe(path, usecols=[9], engine="pandas")


def test_nrows_and_dtype(tmp_path):
    path = make_book(tmp_path / "data.xlsx")
    frame = read_dataframe(path, nrows=1, dtype={"age": "int64"}, engine="pandas")
    assert frame.shape == (1, 3)
    assert str(frame["age"].dtype) == "int64"


def test_duplicate_headers_are_suffixed(tmp_path):
    path = make_book(
        tmp_path / "dupes.xlsx",
        rows=[["a", "a", "a"], [1, 2, 3]],
    )
    assert list(read_dataframe(path, engine="pandas").columns) == ["a", "a.1", "a.2"]


def test_ragged_rows_are_padded(tmp_path):
    path = make_book(
        tmp_path / "ragged.xlsx",
        rows=[["a", "b"], [1], [2, 3, 4]],
    )
    frame = read_dataframe(path, engine="pandas")
    assert list(frame.columns) == ["a", "b", "column_2"]
    first = frame.iloc[0].tolist()
    assert first[0] == 1 and pandas.isna(first[1]) and pandas.isna(first[2])
    assert frame.iloc[1].tolist() == [2, 3, 4]


def test_empty_sheet(tmp_path):
    path = make_book(tmp_path / "empty.xlsx", rows=[])
    assert read_dataframe(path, engine="pandas").shape == (0, 0)
    assert read_dataframe(path, engine="polars").shape == (0, 0)


def test_reader_methods(tmp_path):
    path = make_book(tmp_path / "data.xlsx")
    with ExcelReader(path) as reader:
        assert reader.to_pandas("Data").shape == (2, 3)
        assert reader.to_polars("Data").shape == (2, 3)


def test_engine_auto_uses_an_installed_engine(tmp_path):
    path = make_book(tmp_path / "data.xlsx")
    assert read_dataframe(path).shape == (2, 3)


def test_argument_checks(tmp_path):
    path = make_book(tmp_path / "data.xlsx")
    with pytest.raises(ValueError, match="engine"):
        read_dataframe(path, engine="excel")
    with pytest.raises(ValueError, match="nrows"):
        read_dataframe(path, nrows=-1)
    with pytest.raises(TypeError, match="sheet_name"):
        read_dataframe(path, sheet_name=True)
    with pytest.raises(KeyError, match="missing"):
        read_dataframe(path, "missing")
    with pytest.raises(IndexError, match="out of range"):
        read_dataframe(path, 99)


def test_integer_columns_are_not_silently_floats(tmp_path):
    path = make_book(tmp_path / "ints.xlsx", rows=[["id", "qty", "mixed"], [1, 10, 1.5], [2, 20, 2.0]])
    frame = read_dataframe(path, engine="pandas")
    assert str(frame["id"].dtype) == "int64"
    assert str(frame["qty"].dtype) == "int64"
    assert float(frame["mixed"][1]) == 2.0

    with_missing = make_book(tmp_path / "missing.xlsx", rows=[["id", "qty"], [1, None], [2, 3]])
    frame = read_dataframe(with_missing, engine="pandas")
    assert pandas.isna(frame["qty"][0])
    assert float(frame["qty"][1]) == 3.0


def test_dtype_backend_nullable_and_pyarrow(tmp_path):
    path = make_book(tmp_path / "typed.xlsx", rows=[["name", "qty"], ["a", 1], [None, None]])
    nullable = read_dataframe(path, engine="pandas", dtype_backend="numpy_nullable")
    assert str(nullable["qty"].dtype) == "Int64"
    assert str(nullable["name"].dtype).endswith("string") or str(nullable["name"].dtype).startswith("string")

    pytest.importorskip("pyarrow")
    arrow = read_dataframe(path, engine="pandas", dtype_backend="pyarrow")
    assert str(arrow["qty"].dtype).startswith("int64[pyarrow]")
    assert arrow["qty"].iloc[0] == 1
    assert pandas.isna(arrow["qty"].iloc[1])


def test_sheet_name_list_and_header_int(tmp_path):
    path = make_book(tmp_path / "meta.xlsx")
    with XlsxWriter(path) as writer:
        writer.add_sheet("Meta")
        writer.write_sheet([["report", None], ["name", "age"], ["Alice", 25], ["Bob", 30]])
        writer.add_sheet("Other")
        writer.write_sheet([["extra"], ["x"], [1]])

    frames = read_dataframe(path, sheet_name=["Meta", 1], header=1, engine="pandas")
    assert list(frames) == ["Meta", 1]
    assert list(frames["Meta"].columns) == ["name", "age"]
    assert frames["Meta"]["age"].tolist() == [25, 30]
    assert frames[1]["x"].tolist() == [1]

    skipped = read_dataframe(path, sheet_name="Meta", skiprows=1, header=0, engine="pandas")
    assert list(skipped.columns) == ["name", "age"]
    assert skipped.shape == (2, 2)

    no_header = read_dataframe(path, sheet_name="Meta", header=None, engine="pandas")
    assert list(no_header.columns) == ["column_0", "column_1"]
    assert no_header.shape == (4, 2)


def test_header_levels_build_multiindex_columns(tmp_path):
    path = tmp_path / "levels.xlsx"
    with XlsxWriter(path) as writer:
        writer.add_sheet("Data")
        writer.write_sheet([["A", "A", "B"], ["x", "y", "z"], [1, 2, 3], [4, 5, 6]])
    frame = read_dataframe(path, engine="pandas", header=[0, 1])
    assert list(frame.columns) == [("A", "x"), ("A", "y"), ("B", "z")]
    assert frame.to_numpy().tolist() == [[1, 2, 3], [4, 5, 6]]


def test_names_and_index_col(tmp_path):
    path = make_book(tmp_path / "named.xlsx", rows=[["Alice", 25], ["Bob", 30]])
    named = read_dataframe(path, engine="pandas", header=False, names=["name", "age"])
    assert list(named.columns) == ["name", "age"]
    assert named.shape == (2, 2)
    consumed = read_dataframe(path, engine="pandas", names=["name", "age"])
    assert list(consumed.columns) == ["name", "age"]
    assert consumed["name"].tolist() == ["Bob"]

    indexed = read_dataframe(path, engine="pandas", header=False, names=["name", "age"], index_col="name")
    assert list(indexed.index) == ["Alice", "Bob"]
    assert list(indexed.columns) == ["age"]

    multi = make_book(tmp_path / "multi_idx.xlsx", rows=[["g", 1, 10], ["g", 2, 20], ["h", 1, 30]])
    indexed_multi = read_dataframe(multi, engine="pandas", header=False, names=["grp", "n", "v"], index_col=[0, 1])
    assert list(indexed_multi.index.names) == ["grp", "n"]
    assert indexed_multi["v"].tolist() == [10, 20, 30]


def test_skiprows_forms(tmp_path):
    path = tmp_path / "skip.xlsx"
    with XlsxWriter(path) as writer:
        writer.add_sheet("Data")
        writer.write_sheet([["title"], ["a", "b"], [1, 2], [3, 4]])
    assert list(read_dataframe(path, sheet_name="Data", skiprows=1, engine="pandas").columns) == ["a", "b"]
    assert list(read_dataframe(path, sheet_name="Data", skiprows=[0], engine="pandas").columns) == ["a", "b"]
    assert list(
        read_dataframe(
            path,
            sheet_name="Data",
            skiprows=lambda index: index == 0,
            engine="pandas",
        ).columns
    ) == ["a", "b"]


def test_usecols_range_and_callable(tmp_path):
    path = make_book(tmp_path / "cols.xlsx")
    assert list(read_dataframe(path, engine="pandas", usecols="A:B").columns) == ["name", "age"]
    assert list(read_dataframe(path, engine="pandas", usecols="A,C").columns) == ["name", "when"]
    assert list(read_dataframe(path, engine="pandas", usecols=lambda column: column in {"age", "when"}).columns) == [
        "age",
        "when",
    ]
    assert list(read_dataframe(path, engine="pandas", usecols=[-1]).columns) == ["when"]
    with pytest.raises(ValueError, match="out of range"):
        read_dataframe(path, engine="pandas", usecols="A:Z")
    with pytest.raises(ValueError, match="invalid usecols"):
        read_dataframe(path, engine="pandas", usecols="1:A")


def test_na_values_converters_and_parse_dates(tmp_path):
    path = tmp_path / "values.xlsx"
    with XlsxWriter(path) as writer:
        writer.add_sheet("Data")
        writer.write_sheet([["name", "qty", "when"], ["Alice", 1, "2024-01-05"], ["N/A", "2", "2024-02-06"]])
    frame = read_dataframe(
        path,
        engine="pandas",
        na_values={"name": ["N/A"]},
        converters={"qty": lambda value: int(value)},
    )
    assert pandas.isna(frame["name"].iloc[1])
    assert frame["qty"].tolist() == [1, 2]
    assert str(frame["qty"].dtype) == "int64"

    parsed = read_dataframe(path, engine="pandas", parse_dates=["when"])
    assert str(parsed["when"].dtype).startswith("datetime64")
    assert parsed["when"].iloc[0] == pandas.Timestamp("2024-01-05")
    formatted = read_dataframe(path, engine="pandas", parse_dates={"when": "%Y-%m-%d"})
    assert formatted["when"].iloc[1] == pandas.Timestamp("2024-02-06")
    all_parsed = read_dataframe(path, engine="pandas", parse_dates=True)
    assert all_parsed["when"].iloc[0] == pandas.Timestamp("2024-01-05")


def test_dtype_mapping_and_missing_column_error(tmp_path):
    path = make_book(tmp_path / "dtypes.xlsx")
    frame = read_dataframe(path, engine="pandas", dtype={"age": "int32", 0: "string"})
    assert str(frame["age"].dtype) == "int32"
    with pytest.raises(KeyError, match="not found"):
        read_dataframe(path, engine="pandas", dtype={"missing": "int64"})
    with pytest.raises(TypeError, match="column names or indexes"):
        read_dataframe(path, engine="pandas", dtype={True: "int64"})
    with pytest.raises(IndexError, match="out of range"):
        read_dataframe(path, engine="pandas", dtype={99: "int64"})
    with pytest.raises(TypeError, match="column names or indexes"):
        read_dataframe(path, engine="pandas", dtype={1.5: "int64"})


def test_option_validation_and_usecols_errors(tmp_path):
    path = make_book(tmp_path / "options.xlsx")
    cases = [
        ({"sheet_name": -1}, ValueError, "sheet_name index"),
        ({"sheet_name": [True]}, TypeError, "sheet_name entries"),
        ({"sheet_name": 1.5}, TypeError, "sheet_name must"),
        ({"header": "bad"}, TypeError, "header must"),
        ({"header": -1}, ValueError, "header row"),
        ({"header": [-1]}, ValueError, "header row indexes"),
        ({"names": "ab"}, TypeError, "names must"),
        ({"names": ["a"], "header": ["a"]}, TypeError, "names cannot"),
        ({"usecols": 1.5}, TypeError, "usecols must"),
        ({"dtype": ["a"]}, TypeError, "dtype must"),
        ({"converters": ["a"]}, TypeError, "converters must"),
        ({"skiprows": "all"}, TypeError, "skiprows must"),
        ({"index_col": True}, TypeError, "index_col must"),
        ({"parse_dates": 123}, TypeError, "parse_dates must"),
        ({"parse_dates": "when"}, TypeError, "parse_dates must"),
        ({"dtype_backend": "bogus"}, ValueError, "dtype_backend"),
    ]
    for options, error, match in cases:
        with pytest.raises(error, match=match):
            read_dataframe(path, engine="pandas", **options)

    for value in ("A,,C", "A:B:C", "C:A", "1"):
        with pytest.raises(ValueError, match="invalid usecols"):
            read_dataframe(path, engine="pandas", usecols=value)
    with pytest.raises(ValueError, match="exceeds Excel columns"):
        read_dataframe(path, engine="pandas", usecols="XFE")
    with pytest.raises(ValueError, match="non-negative"):
        read_dataframe(path, engine="pandas", skiprows=-1)
    with pytest.raises(TypeError, match="entries"):
        read_dataframe(path, engine="pandas", skiprows=["bad"])
    with pytest.raises(ValueError, match="non-negative"):
        read_dataframe(path, engine="pandas", skiprows=[-1])


def test_converters_na_values_and_parse_dates_edges(tmp_path):
    path = tmp_path / "edges.xlsx"
    with XlsxWriter(path) as writer:
        writer.add_sheet("Data")
        writer.write_sheet(
            [
                ["name", "id", "when"],
                ["Alice", 1, "2024-01-05"],
                ["N/A", 2, "2024-02-06"],
                ["Bob", 3, "2024-03-07"],
            ]
        )
    global_na = read_dataframe(path, engine="pandas", na_values=["N/A", "-"])
    assert pandas.isna(global_na["name"].iloc[1])
    converted = read_dataframe(path, engine="pandas", converters={-1: lambda value: str(value)})
    assert converted.shape == (3, 3)
    subset = read_dataframe(path, engine="pandas", usecols=[0], converters={1: str})
    assert list(subset.columns) == ["name"]
    with pytest.raises(TypeError, match="column names or indexes"):
        read_dataframe(path, engine="pandas", converters={True: str})
    with pytest.raises(TypeError, match="column names or indexes"):
        read_dataframe(path, engine="pandas", converters={1.5: str})
    with pytest.raises(IndexError, match="out of range"):
        read_dataframe(path, engine="pandas", converters={99: str})
    with pytest.raises(KeyError, match="not found"):
        read_dataframe(path, engine="pandas", converters={"missing": str})
    with pytest.raises(TypeError, match="must be callable"):
        read_dataframe(path, engine="pandas", converters={"id": 123})

    parsed = read_dataframe(path, engine="pandas", parse_dates=True)
    assert str(parsed["id"].dtype) == "int64"
    assert parsed["when"].iloc[0] == pandas.Timestamp("2024-01-05")


def test_empty_dataframe_headers_and_multiindex_blank_cells(tmp_path):
    empty = make_book(tmp_path / "empty_headers.xlsx", rows=[])
    assert read_dataframe(empty, engine="pandas", header=False).shape == (0, 0)
    assert read_dataframe(empty, engine="pandas", header=[0, 1]).shape == (0, 0)

    path = tmp_path / "blank_levels.xlsx"
    with XlsxWriter(path) as writer:
        writer.add_sheet("Data")
        writer.write_sheet([["A", None, "B"], ["x", "y", "z"], [1, 2, 3]])
    frame = read_dataframe(path, engine="pandas", header=[0, 1])
    assert list(frame.columns) == [("A", "x"), ("A", "y"), ("B", "z")]


def test_chunksize_and_iter_dataframes(tmp_path):
    path = make_book(
        tmp_path / "chunks.xlsx",
        rows=[["id", "value"]] + [[index, index * 2] for index in range(5)],
    )
    chunks = list(read_dataframe(path, engine="pandas", chunksize=2))
    assert [chunk.shape for chunk in chunks] == [(2, 2), (2, 2), (1, 2)]
    assert [chunk["id"].tolist() for chunk in chunks] == [[0, 1], [2, 3], [4]]
    assert all(list(chunk.columns) == ["id", "value"] for chunk in chunks)

    limited = list(iter_dataframes(path, chunksize=2, nrows=3, engine="pandas"))
    assert [chunk.shape for chunk in limited] == [(2, 2), (1, 2)]

    with ExcelReader(path) as reader:
        reader_chunks = list(reader.to_pandas(chunksize=4))
        assert [chunk.shape for chunk in reader_chunks] == [(4, 2), (1, 2)]

    with pytest.raises(ValueError, match="chunksize"):
        read_dataframe(path, engine="pandas", chunksize=0)
    with pytest.raises(ValueError, match="single sheet"):
        read_dataframe(path, engine="pandas", sheet_name=None, chunksize=2)
    with pytest.raises(ValueError, match="single sheet"):
        read_dataframe(path, engine="pandas", sheet_name=[0], chunksize=2)
    with pytest.raises(TypeError, match="single sheet"):
        iter_dataframes(path, sheet_name=None)  # type: ignore[arg-type]


def test_polars_new_options_and_unsupported_pandas_only(tmp_path):
    path = make_book(tmp_path / "polars.xlsx")
    frame = read_dataframe(
        path,
        engine="polars",
        skiprows=0,
        usecols="A,B",
        converters={"age": lambda value: value + 1},
        na_values={"name": "Bob"},
    )
    assert frame.shape == (2, 2)
    assert frame["age"].to_list() == [26, 31]
    assert frame["name"].to_list()[1] is None
    chunks = list(read_dataframe(path, engine="polars", chunksize=1))
    assert [chunk.shape for chunk in chunks] == [(1, 3), (1, 3)]
    with pytest.raises(ValueError, match="only supported"):
        read_dataframe(path, engine="polars", index_col=0)
    with pytest.raises(ValueError, match="only supported"):
        read_dataframe(path, engine="polars", dtype_backend="numpy_nullable")
    with pytest.raises(ValueError, match="only supported"):
        read_dataframe(path, engine="polars", parse_dates=["when"])
    casted = read_dataframe(path, engine="polars", dtype={"age": polars.Int32})
    assert casted.schema["age"] == polars.Int32
    with pytest.raises(ValueError, match="MultiIndex columns"):
        read_dataframe(path, engine="polars", header=[0, 1])
