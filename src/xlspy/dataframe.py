"""Optional pandas / polars integration for the xlspy writers.

Writing a DataFrame is a thin conversion layer on top of ``write_sheet``: an
existing DataFrame is turned into rows of plain Python values (``str``,
``int``, ``float``, ``bool``, ``Decimal``, ``datetime``, ``date``, ``time``,
``timedelta``, ``None`` and ``(value, format)`` tuples) that the XLSB/XLSX
writers already understand.

Neither pandas nor polars is required by xlspy. This module never imports
either of them at import time -- they are imported lazily only when a
DataFrame-like object is actually passed in. That is why ``import xlspy``
works on a bare installation with no third-party dependencies.
"""

from __future__ import annotations

from collections.abc import Callable, Iterator, Mapping, Sequence
import importlib.util
import re
import warnings
from typing import TYPE_CHECKING, Any, TypeVar, cast

from ._dataframe_rows import dataframe_to_rows as dataframe_to_rows
from .reader import ExcelReader
from .refs import _column_index
from .writer import XlsbWriter
from .xlsx_writer import XlsxWriter

if TYPE_CHECKING:
    from ._metadata import SheetProtection
    from ._output import WriteTarget
    from .styles import Style

_Target = TypeVar("_Target", bound="WriteTarget")


def _frames_to_write(df: Any, sheet_name: str) -> list[tuple[str, Any]]:
    """Expand a DataFrame or a ``{sheet_name: DataFrame}`` mapping into entries."""
    if not isinstance(df, Mapping):
        return [(sheet_name, df)]
    if sheet_name != "Sheet1":
        raise ValueError("sheet_name cannot be combined with a mapping of DataFrames")
    if not df:
        raise ValueError("the mapping of DataFrames is empty")
    entries = list(df.items())
    for name, _ in entries:
        if not isinstance(name, str):
            raise TypeError("sheet names in a DataFrame mapping must be strings")
    return entries


def to_xlsx(
    df: Any,
    path: _Target,
    sheet_name: str = "Sheet1",
    *,
    include_index: bool = False,
    na_rep: Any = None,
    formats: dict[str, str] | None = None,
    table: str | None = None,
    header_style: Style | None = None,
    styles: dict | None = None,
    merges: list[str] | tuple[str, ...] | None = None,
    conditional_formats: list | tuple | None = None,
    tables: Any = None,
    column_widths: dict | None = None,
    autofit_rows: int | None = 1000,
    autofit_padding: float = 0.0,
    hidden_columns: Any = None,
    row_heights: dict | None = None,
    hidden_rows: Any = None,
    row_groups: Any = None,
    column_groups: Any = None,
    freeze_panes: str | None = None,
    auto_filter: bool | None = None,
    charts: Any = None,
    comments: Any = None,
    threaded_comments: Any = None,
    sheet_protection: SheetProtection | None = None,
    **writer_kwargs: Any,
) -> _Target:
    """Write a DataFrame straight to an ``.xlsx`` file and return ``path``.

    A failed conversion leaves ``path`` as it was: the writer stages the file
    and publishes it only on success. Pass a ``{sheet_name: DataFrame}``
    mapping as ``df`` to write several sheets in one call, and ``table="Name"``
    to make the sheet an Excel table with headers and filters.

    Examples:
        ```python
        import pandas as pd

        from xlspy import to_xlsx

        df = pd.DataFrame({"name": ["Alice", "Bob"], "age": [25, 30]})
        to_xlsx(df, "people.xlsx")
        to_xlsx({"People": df, "Notes": df.head(1)}, "report.xlsx")
        to_xlsx(df, "people.xlsx", table="PeopleTable")
        ```

        All sheet options of ``write_dataframe`` are accepted as keywords:

        ```python
        to_xlsx(df, "people.xlsx", freeze_panes="A2", include_index=True)
        ```

    See Also:
        `to_xlsb` for the binary format, and `XlsxWriter.write_dataframe` for
        writing into a workbook that already has sheets and objects.
    """
    entries = _frames_to_write(df, sheet_name)
    with XlsxWriter(path, **writer_kwargs) as writer:
        for name, frame in entries:
            writer.add_sheet(name)
            writer.write_dataframe(
                frame,
                include_index=include_index,
                na_rep=na_rep,
                formats=formats,
                table=table,
                header_style=header_style,
                styles=styles,
                merges=merges,
                conditional_formats=conditional_formats,
                tables=tables,
                column_widths=column_widths,
                autofit_rows=autofit_rows,
                autofit_padding=autofit_padding,
                hidden_columns=hidden_columns,
                row_heights=row_heights,
                hidden_rows=hidden_rows,
                row_groups=row_groups,
                column_groups=column_groups,
                freeze_panes=freeze_panes,
                auto_filter=auto_filter,
                charts=charts,
                comments=comments,
                threaded_comments=threaded_comments,
                sheet_protection=sheet_protection,
            )
    return path


def to_xlsb(
    df: Any,
    path: _Target,
    sheet_name: str = "Sheet1",
    *,
    include_index: bool = False,
    na_rep: Any = None,
    formats: dict[str, str] | None = None,
    table: str | None = None,
    header_style: Style | None = None,
    styles: dict | None = None,
    merges: list[str] | tuple[str, ...] | None = None,
    column_widths: dict | None = None,
    autofit_rows: int | None = 1000,
    autofit_padding: float = 0.0,
    hidden_columns: Any = None,
    row_heights: dict | None = None,
    hidden_rows: Any = None,
    row_groups: Any = None,
    column_groups: Any = None,
    freeze_panes: str | None = None,
    auto_filter: bool | None = None,
    charts: Any = None,
    tables: Any = None,
    conditional_formats: Any = None,
    comments: Any = None,
    sheet_protection: SheetProtection | None = None,
    **writer_kwargs: Any,
) -> _Target:
    """Write a DataFrame straight to an ``.xlsb`` file and return ``path``.

    A failed conversion leaves ``path`` as it was: the writer stages the file
    and publishes it only on success. Pass a ``{sheet_name: DataFrame}``
    mapping as ``df`` to write several sheets in one call, and ``table="Name"``
    to make the sheet an Excel table with headers and filters.

    Examples:
        ```python
        import polars as pl

        from xlspy import to_xlsb

        df = pl.DataFrame({"name": ["Alice", "Bob"], "age": [25, 30]})
        to_xlsb(df, "people.xlsb")
        to_xlsb({"People": df, "Notes": df.head(1)}, "report.xlsb")
        to_xlsb(df, "people.xlsb", table="PeopleTable")
        ```

        The result is a binary XLSB workbook. Use `XlsbWriter.write_dataframe`
        for charts, styles or other workbook objects.

    See Also:
        `to_xlsx` for maximum compatibility, and `XlsbWriter` for the full
        writer API.
    """
    entries = _frames_to_write(df, sheet_name)
    with XlsbWriter(path, **writer_kwargs) as writer:
        for name, frame in entries:
            writer.add_sheet(name)
            writer.write_dataframe(
                frame,
                include_index=include_index,
                na_rep=na_rep,
                formats=formats,
                table=table,
                header_style=header_style,
                styles=styles,
                merges=merges,
                column_widths=column_widths,
                autofit_rows=autofit_rows,
                autofit_padding=autofit_padding,
                hidden_columns=hidden_columns,
                row_heights=row_heights,
                hidden_rows=hidden_rows,
                row_groups=row_groups,
                column_groups=column_groups,
                freeze_panes=freeze_panes,
                auto_filter=auto_filter,
                charts=charts,
                tables=tables,
                conditional_formats=conditional_formats,
                comments=comments,
                sheet_protection=sheet_protection,
            )
    return path


def _frame_engine(engine: str) -> str:
    if engine not in ("auto", "pandas", "polars"):
        raise ValueError("engine must be 'auto', 'pandas' or 'polars'")
    if engine == "auto":
        if importlib.util.find_spec("pandas") is not None:
            return "pandas"
        if importlib.util.find_spec("polars") is not None:
            return "polars"
        raise ImportError("read_dataframe needs pandas or polars; install one of them")
    return engine


def _column_name(value: Any, index: int) -> str:
    if value is None or value == "":
        return f"column_{index}"
    return str(value)


def _dedupe_columns(columns: Sequence[str]) -> list[str]:
    seen: dict[str, int] = {}
    result = []
    for name in columns:
        count = seen.get(name, 0)
        seen[name] = count + 1
        result.append(name if count == 0 else f"{name}.{count}")
    return result


def _frame_parse_usecols_string(value: str) -> list[int]:
    indices: list[int] = []
    for area in value.split(","):
        part = area.strip()
        if not part:
            raise ValueError(f"invalid usecols range {value!r}")
        if ":" in part:
            start_text, separator, end_text = part.partition(":")
            if not separator or ":" in end_text:
                raise ValueError(f"invalid usecols range {value!r}")
            start_text, end_text = start_text.strip().upper(), end_text.strip().upper()
            if not re.fullmatch(r"[A-Z]{1,3}", start_text) or not re.fullmatch(r"[A-Z]{1,3}", end_text):
                raise ValueError(f"invalid usecols range {value!r}")
            start = _column_index(start_text)
            end = _column_index(end_text)
            if end < start:
                raise ValueError(f"invalid usecols range {value!r}")
            indices.extend(range(start, end + 1))
        else:
            label = part.upper()
            if not re.fullmatch(r"[A-Z]{1,3}", label):
                raise ValueError(f"invalid usecols range {value!r}")
            indices.append(_column_index(label))
    if any(index >= 16384 for index in indices):
        raise ValueError(f"usecols range exceeds Excel columns: {value!r}")
    return indices


def _frame_resolve_usecols(usecols: Any, columns: Sequence[Any]) -> list[int]:
    if isinstance(usecols, str):
        requested = _frame_parse_usecols_string(usecols)
        for index in requested:
            if not 0 <= index < len(columns):
                raise ValueError(f"usecols index {index} is out of range for {len(columns)} columns")
        return requested
    if callable(usecols):
        return [index for index, column in enumerate(columns) if usecols(column)]
    indices = []
    for item in cast(Sequence[Any], usecols):
        if isinstance(item, int) and not isinstance(item, bool):
            index = item + len(columns) if item < 0 else item
            if not 0 <= index < len(columns):
                raise ValueError(f"usecols index {item} is out of range for {len(columns)} columns")
            indices.append(index)
        elif isinstance(item, str):
            try:
                indices.append(columns.index(item))
            except ValueError:
                raise ValueError(f"usecols column {item!r} not found") from None
        else:
            raise TypeError("usecols entries must be column names or indexes")
    return indices


def _frame_header_kind(header: Any, has_names: bool) -> tuple[str, list[int], list[Any] | None]:
    if header is None or header is False:
        return "none", [], None
    if header is True:
        return "row", [0], None
    if isinstance(header, int) and not isinstance(header, bool):
        if header < 0:
            raise ValueError("header row index must be zero or greater")
        return "row", [header], None
    if isinstance(header, Sequence) and not isinstance(header, (str, bytes, bytearray)):
        values = list(header)
        if values and all(isinstance(value, int) and not isinstance(value, bool) for value in values):
            if any(value < 0 for value in values):
                raise ValueError("header row indexes must be zero or greater")
            return "rows", values, None
        if has_names:
            raise TypeError("names cannot be combined with a header sequence of column names")
        return "none", [], values
    raise TypeError("header must be a bool, an int, or a sequence of column names")


def _frame_consume_header_rows(rows: Iterator[list[Any]], positions: Sequence[int]) -> dict[int, list[Any]]:
    wanted = set(positions)
    stored: dict[int, list[Any]] = {}
    for index in range(max(positions) + 1):
        row = next(rows, None)
        if row is None:
            break
        if index in wanted:
            stored[index] = row
    return stored


def _frame_multiindex_columns(positions: Sequence[int], header_rows: Mapping[int, list[Any]]) -> list[tuple[str, ...]]:
    headers = [list(header_rows.get(position, [])) for position in positions]
    width = max((len(row) for row in headers), default=0)
    if width == 0:
        return []
    levels: list[list[str]] = []
    for row in headers:
        padded = row + [None] * (width - len(row))
        last: Any = padded[0] if padded else None
        for index in range(width):
            value = padded[index]
            if value is None or value == "":
                padded[index] = last
            else:
                last = value
        levels.append(["" if value is None else str(value) for value in padded])
    return [tuple(level[index] for level in levels) for index in range(width)]


def _frame_skip_rows(rows: Iterator[list[Any]], skiprows: Any) -> Iterator[list[Any]]:
    if skiprows is None:
        yield from rows
        return
    if isinstance(skiprows, bool):
        raise TypeError("skiprows must be an int, a sequence of row indexes or a callable")
    if isinstance(skiprows, int):
        if skiprows < 0:
            raise ValueError("skiprows must be non-negative")
        for index, row in enumerate(rows):
            if index >= skiprows:
                yield row
        return
    if callable(skiprows):
        for index, row in enumerate(rows):
            if not skiprows(index):
                yield row
        return
    if isinstance(skiprows, Sequence) and not isinstance(skiprows, (str, bytes, bytearray)):
        skipped: set[int] = set()
        for item in skiprows:
            if isinstance(item, bool) or not isinstance(item, int):
                raise TypeError("skiprows entries must be non-negative ints")
            if item < 0:
                raise ValueError("skiprows entries must be non-negative")
            skipped.add(item)
        for index, row in enumerate(rows):
            if index not in skipped:
                yield row
        return
    raise TypeError("skiprows must be an int, a sequence of row indexes or a callable")


def _frame_column_label(key: Any, columns: Sequence[Any], option: str) -> Any:
    if isinstance(key, bool):
        raise TypeError(f"{option} keys must be column names or indexes")
    if isinstance(key, int):
        index = key + len(columns) if key < 0 else key
        if not 0 <= index < len(columns):
            raise IndexError(f"column index {key} is out of range for {len(columns)} columns")
        return columns[index]
    if isinstance(key, str):
        try:
            return columns[columns.index(key)]
        except ValueError:
            raise KeyError(f"{option} column {key!r} not found") from None
    raise TypeError(f"{option} keys must be column names or indexes")


def _frame_option_position(
    key: Any,
    all_columns: Sequence[Any],
    output_columns: Sequence[Any],
    source_indices: list[int] | None,
    option: str,
) -> int | None:
    if isinstance(key, bool):
        raise TypeError(f"{option} keys must be column names or indexes")
    if isinstance(key, int):
        index = key + len(all_columns) if key < 0 else key
        if not 0 <= index < len(all_columns):
            raise IndexError(f"column index {key} is out of range for {len(all_columns)} columns")
        if source_indices is None:
            return index
        return source_indices.index(index) if index in source_indices else None
    if isinstance(key, str):
        try:
            return output_columns.index(key)
        except ValueError:
            raise KeyError(f"{option} column {key!r} not found") from None
    raise TypeError(f"{option} keys must be column names or indexes")


def _frame_resolve_converters(
    converters: Mapping[Any, Any] | None,
    all_columns: Sequence[Any],
    output_columns: Sequence[Any],
    source_indices: list[int] | None,
) -> dict[int, Callable[[Any], Any]]:
    resolved: dict[int, Callable[[Any], Any]] = {}
    if not converters:
        return resolved
    for key, function in converters.items():
        if not callable(function):
            raise TypeError(f"converter for column {key!r} must be callable")
        position = _frame_option_position(key, all_columns, output_columns, source_indices, "converters")
        if position is not None:
            resolved[position] = function
    return resolved


def _frame_na_markers(value: Any) -> set[Any]:
    if isinstance(value, (str, bytes, bytearray)) or not isinstance(value, Sequence):
        return {value}
    return set(value)


def _frame_resolve_na_values(
    na_values: Any,
    all_columns: Sequence[Any],
    output_columns: Sequence[Any],
    source_indices: list[int] | None,
) -> tuple[dict[int, set[Any]], set[Any] | None]:
    if na_values is None:
        return {}, None
    if isinstance(na_values, Mapping):
        resolved: dict[int, set[Any]] = {}
        for key, value in na_values.items():
            position = _frame_option_position(key, all_columns, output_columns, source_indices, "na_values")
            if position is not None:
                resolved[position] = _frame_na_markers(value)
        return resolved, None
    markers = _frame_na_markers(na_values)
    return {}, markers


def _frame_cell_value(value: Any) -> Any:
    if isinstance(value, float) and value.is_integer() and abs(value) <= 9_007_199_254_740_992:
        return int(value)
    return value


class _FrameSheetPlan:
    """Header handling and row conversion shared by full and chunked reads."""

    def __init__(
        self,
        rows: Iterator[list[Any]],
        *,
        header: Any,
        names: Sequence[Any] | None,
        usecols: Any,
        converters: Mapping[Any, Any] | None,
        na_values: Any,
    ) -> None:
        self._rows = rows
        self._pending: list[Any] | None = None
        self.multi_columns = False
        mode, positions, legacy_labels = _frame_header_kind(header, names is not None)
        all_columns: list[Any] | None = None
        if mode != "none":
            header_rows = _frame_consume_header_rows(rows, positions)
            if names is not None:
                all_columns = [str(value) for value in names]
            elif mode == "rows":
                all_columns = _frame_multiindex_columns(positions, header_rows)
                self.multi_columns = True
            else:
                header_row = header_rows.get(positions[0])
                all_columns = (
                    _dedupe_columns([_column_name(value, index) for index, value in enumerate(header_row)])
                    if header_row is not None
                    else []
                )
        elif names is not None:
            all_columns = [str(value) for value in names]
        elif legacy_labels is not None:
            all_columns = [str(value) for value in legacy_labels]
        if all_columns is None:
            first = next(rows, None)
            if first is None:
                all_columns = []
            else:
                all_columns = [f"column_{index}" for index in range(len(first))]
                self._pending = first
        if usecols is None:
            self._source_indices: list[int] | None = None
            self.columns: list[Any] = all_columns
        else:
            self._source_indices = _frame_resolve_usecols(usecols, all_columns)
            self.columns = [all_columns[index] for index in self._source_indices]
        self._converters = _frame_resolve_converters(converters, all_columns, self.columns, self._source_indices)
        self._na_values, self._global_na = _frame_resolve_na_values(
            na_values, all_columns, self.columns, self._source_indices
        )

    def raw_rows(self) -> Iterator[list[Any]]:
        if self._pending is not None:
            pending = self._pending
            self._pending = None
            yield pending
        yield from self._rows

    def convert_row(self, row: list[Any]) -> tuple[list[Any], int]:
        added = 0
        if self._source_indices is None:
            if len(row) > len(self.columns):
                old_width = len(self.columns)
                self.columns.extend(f"column_{index}" for index in range(old_width, len(row)))
                added = len(row) - old_width
            width = len(self.columns)
            source_values = [row[index] if index < len(row) else None for index in range(width)]
        else:
            source_values = [row[index] if index < len(row) else None for index in self._source_indices]
        return [self._convert_value(position, value) for position, value in enumerate(source_values)], added

    def _convert_value(self, position: int, value: Any) -> Any:
        value = _frame_cell_value(value)
        markers = self._na_values.get(position, self._global_na)
        if value is not None and markers and value in markers:
            value = None
        converter = self._converters.get(position)
        if converter is not None and value is not None:
            value = converter(value)
        return value


def _frame_rows_to_columns(width: int, rows: Sequence[list[Any]]) -> list[list[Any]]:
    result: list[list[Any]] = [[] for _ in range(width)]
    for row in rows:
        for index in range(width):
            result[index].append(row[index] if index < len(row) else None)
    return result


def _frame_parse_dates(frame: Any, parse_dates: Any, columns: Sequence[Any]) -> Any:
    if not parse_dates:
        return frame
    pd = importlib.import_module("pandas")

    if parse_dates is True:
        for column in list(frame.columns):
            series = frame[column]
            if not (pd.api.types.is_string_dtype(series.dtype) or series.dtype == object):
                continue
            try:
                with warnings.catch_warnings():
                    warnings.simplefilter("ignore", UserWarning)
                    parsed = pd.to_datetime(series)
            except (ValueError, TypeError, OverflowError):
                continue
            if parsed.notna().any() or series.notna().sum() == 0:
                frame[column] = parsed
        return frame
    if isinstance(parse_dates, Mapping):
        for key, fmt in parse_dates.items():
            label = _frame_column_label(key, columns, "parse_dates")
            frame[label] = pd.to_datetime(frame[label], format=fmt)
        return frame
    if isinstance(parse_dates, Sequence) and not isinstance(parse_dates, (str, bytes, bytearray)):
        for key in parse_dates:
            label = _frame_column_label(key, columns, "parse_dates")
            frame[label] = pd.to_datetime(frame[label])
        return frame
    raise TypeError("parse_dates must be a bool, a sequence of columns or a mapping of column to format")


def _frame_build_pandas(
    columns: list[Any],
    multi_columns: bool,
    columns_data: list[list[Any]],
    *,
    dtype: Mapping[Any, Any] | None,
    dtype_backend: str | None,
    parse_dates: Any,
    index_col: Any,
) -> Any:
    pd = importlib.import_module("pandas")

    frame = pd.DataFrame(dict(enumerate(columns_data)))
    if columns:
        if multi_columns:
            frame.columns = pd.MultiIndex.from_tuples(columns)
        else:
            frame.columns = pd.Index(columns)
    if dtype_backend is not None:
        frame = frame.convert_dtypes(dtype_backend=dtype_backend)
    if parse_dates:
        frame = _frame_parse_dates(frame, parse_dates, columns)
    if dtype:
        resolved = {_frame_column_label(key, columns, "dtype"): target for key, target in dtype.items()}
        frame = frame.astype(resolved)
    if index_col is not None:
        raw_labels = (
            list(index_col)
            if isinstance(index_col, Sequence) and not isinstance(index_col, (str, bytes, bytearray))
            else [index_col]
        )
        labels = [_frame_column_label(item, columns, "index_col") for item in raw_labels]
        frame = frame.set_index(labels)
    return frame


def _frame_build_polars(
    columns: list[Any],
    multi_columns: bool,
    columns_data: list[list[Any]],
    *,
    dtype: Mapping[Any, Any] | None,
) -> Any:
    if multi_columns:
        raise ValueError("MultiIndex columns are only supported with engine='pandas'")
    pl = importlib.import_module("polars")

    frame = pl.DataFrame(
        {str(column): values for column, values in zip(columns, columns_data, strict=True)},
        infer_schema_length=None,
    )
    if dtype:
        resolved = {str(_frame_column_label(key, columns, "dtype")): target for key, target in dtype.items()}
        frame = cast(Any, frame).cast(resolved)
    return frame


def _frame_build(
    engine: str,
    columns: list[Any],
    multi_columns: bool,
    columns_data: list[list[Any]],
    *,
    dtype: Mapping[Any, Any] | None,
    dtype_backend: str | None,
    parse_dates: Any,
    index_col: Any,
) -> Any:
    if engine == "pandas":
        return _frame_build_pandas(
            columns,
            multi_columns,
            columns_data,
            dtype=dtype,
            dtype_backend=dtype_backend,
            parse_dates=parse_dates,
            index_col=index_col,
        )
    if index_col is not None:
        raise ValueError("index_col is only supported with engine='pandas'")
    if dtype_backend is not None:
        raise ValueError("dtype_backend is only supported with engine='pandas'")
    if parse_dates:
        raise ValueError("parse_dates is only supported with engine='pandas'")
    return _frame_build_polars(columns, multi_columns, columns_data, dtype=dtype)


def _frame_sheet_name(names: Sequence[str], sheet_name: Any) -> str:
    if isinstance(sheet_name, int) and not isinstance(sheet_name, bool):
        try:
            return names[sheet_name]
        except IndexError:
            raise IndexError(
                f"sheet index {sheet_name} is out of range; the workbook has {len(names)} sheets"
            ) from None
    if isinstance(sheet_name, str):
        if sheet_name not in names:
            raise KeyError(f"sheet {sheet_name!r} not found")
        return sheet_name
    raise TypeError("sheet_name must be a name or an index")


def _read_sheet(
    reader: Any,
    name: str,
    *,
    header: Any,
    names: Sequence[Any] | None,
    usecols: Any,
    skiprows: Any,
    nrows: int | None,
    dtype: Mapping[Any, Any] | None,
    dtype_backend: str | None,
    parse_dates: Any,
    index_col: Any,
    converters: Mapping[Any, Any] | None,
    na_values: Any,
    engine: str,
    data_only: bool,
) -> Any:
    rows = _frame_skip_rows(reader.get_rows(name, data_only=data_only), skiprows)
    plan = _FrameSheetPlan(
        rows,
        header=header,
        names=names,
        usecols=usecols,
        converters=converters,
        na_values=na_values,
    )
    columns = plan.columns
    data_columns: list[list[Any]] = [[] for _ in columns]
    count = 0
    if nrows != 0:
        for row in plan.raw_rows():
            if nrows is not None and count >= nrows:
                break
            values, added = plan.convert_row(row)
            if added:
                for _ in range(added):
                    data_columns.append([None] * count)
            for position, value in enumerate(values):
                data_columns[position].append(value)
            count += 1
    return _frame_build(
        engine,
        columns,
        plan.multi_columns,
        data_columns,
        dtype=dtype,
        dtype_backend=dtype_backend,
        parse_dates=parse_dates,
        index_col=index_col,
    )


def _iter_sheet_chunks(
    reader: Any,
    sheet_name: str | int,
    *,
    chunksize: int,
    header: Any,
    names: Sequence[Any] | None,
    usecols: Any,
    skiprows: Any,
    nrows: int | None,
    dtype: Mapping[Any, Any] | None,
    dtype_backend: str | None,
    parse_dates: Any,
    index_col: Any,
    converters: Mapping[Any, Any] | None,
    na_values: Any,
    engine: str,
    data_only: bool,
) -> Iterator[Any]:
    sheet_names = reader.get_sheet_names()
    name = _frame_sheet_name(sheet_names, sheet_name)
    rows = _frame_skip_rows(reader.get_rows(name, data_only=data_only), skiprows)
    plan = _FrameSheetPlan(
        rows,
        header=header,
        names=names,
        usecols=usecols,
        converters=converters,
        na_values=na_values,
    )
    chunk: list[list[Any]] = []
    for count, row in enumerate(plan.raw_rows()):
        if nrows is not None and count >= nrows:
            break
        values, _added = plan.convert_row(row)
        chunk.append(values)
        if len(chunk) >= chunksize:
            snapshot = list(plan.columns)
            data = _frame_rows_to_columns(len(snapshot), chunk)
            yield _frame_build(
                engine,
                snapshot,
                plan.multi_columns,
                data,
                dtype=dtype,
                dtype_backend=dtype_backend,
                parse_dates=parse_dates,
                index_col=index_col,
            )
            chunk = []
    if chunk:
        snapshot = list(plan.columns)
        data = _frame_rows_to_columns(len(snapshot), chunk)
        yield _frame_build(
            engine,
            snapshot,
            plan.multi_columns,
            data,
            dtype=dtype,
            dtype_backend=dtype_backend,
            parse_dates=parse_dates,
            index_col=index_col,
        )


def _validate_sheet_name(sheet_name: Any) -> None:
    if isinstance(sheet_name, bool):
        raise TypeError("sheet_name must be a name, an index, a list of names or indexes, or None")
    if isinstance(sheet_name, (str, int)) or sheet_name is None:
        if isinstance(sheet_name, int) and sheet_name < 0:
            raise ValueError("sheet_name index must be zero or greater")
        return
    if isinstance(sheet_name, Sequence) and not isinstance(sheet_name, (str, bytes, bytearray)):
        for item in sheet_name:
            if isinstance(item, bool) or not isinstance(item, (str, int)):
                raise TypeError("sheet_name entries must be a name or an index")
        return
    raise TypeError("sheet_name must be a name, an index, a list of names or indexes, or None")


def _validate_frame_read_options(
    *,
    sheet_name: Any,
    header: Any,
    names: Any,
    usecols: Any,
    nrows: Any,
    dtype: Any,
    skiprows: Any,
    index_col: Any,
    parse_dates: Any,
    converters: Any,
    na_values: Any,
    dtype_backend: Any,
    chunksize: Any,
) -> None:
    _validate_sheet_name(sheet_name)
    if nrows is not None and (not isinstance(nrows, int) or isinstance(nrows, bool) or nrows < 0):
        raise ValueError("nrows must be a non-negative int or None")
    if not (
        header is None
        or isinstance(header, (bool, int))
        or (isinstance(header, Sequence) and not isinstance(header, (str, bytes, bytearray)))
    ):
        raise TypeError("header must be a bool, an int, or a sequence of column names")
    if isinstance(header, int) and not isinstance(header, bool) and header < 0:
        raise ValueError("header row index must be zero or greater")
    if names is not None and (not isinstance(names, Sequence) or isinstance(names, (str, bytes, bytearray))):
        raise TypeError("names must be a sequence of column names")
    _frame_header_kind(header, names is not None)
    if usecols is not None and not (
        isinstance(usecols, str)
        or callable(usecols)
        or (isinstance(usecols, Sequence) and not isinstance(usecols, (str, bytes, bytearray)))
    ):
        raise TypeError("usecols must be a sequence of names or indexes, an Excel range or a callable")
    if dtype is not None and not isinstance(dtype, Mapping):
        raise TypeError("dtype must be a mapping of column names to dtypes")
    if converters is not None and not isinstance(converters, Mapping):
        raise TypeError("converters must be a mapping of column names to callables")
    if isinstance(skiprows, bool) or (
        skiprows is not None
        and not isinstance(skiprows, int)
        and not callable(skiprows)
        and not (isinstance(skiprows, Sequence) and not isinstance(skiprows, (str, bytes, bytearray)))
    ):
        raise TypeError("skiprows must be an int, a sequence of row indexes or a callable")
    if index_col is not None and not (
        (isinstance(index_col, (str, int)) and not isinstance(index_col, bool))
        or (isinstance(index_col, Sequence) and not isinstance(index_col, (str, bytes, bytearray)))
    ):
        raise TypeError("index_col must be a column name, an index or a sequence of them")
    if parse_dates not in (False, True, None) and not isinstance(parse_dates, (Mapping, Sequence)):
        raise TypeError("parse_dates must be a bool, a sequence of columns or a mapping")
    if isinstance(parse_dates, (str, bytes, bytearray)):
        raise TypeError("parse_dates must be a bool, a sequence of columns or a mapping")
    if dtype_backend not in (None, "numpy_nullable", "pyarrow"):
        raise ValueError("dtype_backend must be None, 'numpy_nullable' or 'pyarrow'")
    if chunksize is not None and (isinstance(chunksize, bool) or not isinstance(chunksize, int) or chunksize <= 0):
        raise ValueError("chunksize must be a positive int or None")
    if chunksize is not None and (
        sheet_name is None or (isinstance(sheet_name, Sequence) and not isinstance(sheet_name, (str, bytes, bytearray)))
    ):
        raise ValueError("chunksize is only supported for a single sheet")


def read_dataframe(
    source: Any,
    sheet_name: str | int | Sequence[str | int] | None = 0,
    *,
    header: bool | int | Sequence[str] | None = True,
    names: Sequence[str] | None = None,
    usecols: Any = None,
    nrows: int | None = None,
    dtype: Mapping[Any, Any] | None = None,
    engine: str = "auto",
    data_only: bool = True,
    skiprows: Any = None,
    index_col: Any = None,
    parse_dates: Any = False,
    converters: Mapping[Any, Any] | None = None,
    na_values: Any = None,
    dtype_backend: str | None = None,
    chunksize: int | None = None,
) -> Any:
    """Read a worksheet straight into a pandas or polars DataFrame.

    ``source`` is a path, a binary file object or an open `ExcelReader`.
    ``sheet_name`` is a name, a zero-based index, None for every sheet (a
    ``{name: DataFrame}`` mapping), or a list of names/indexes (a mapping keyed
    by those requested names/indexes). The sheet is streamed into column
    buffers, so it is not materialized as a list of rows first; with
    ``chunksize`` the result is an iterator of bounded DataFrames.

    For full pandas parity (MultiIndex headers/indexes, ``na_values`` defaults,
    ``skipfooter``, ``comment``, ``thousands``, ``decimal`` and the rest), use
    ``pd.read_excel(..., engine="xlspy")`` after ``xlspy.register_pandas()``.

    Args:
        header: True uses the first row as column names, False/None generates
            ``column_0``, ``column_1``..., an int selects that zero-based row as
            the header, a list of ints builds MultiIndex columns from those
            rows, and a sequence of strings supplies the names and treats the
            first row as data.
        names: Column names to apply; with a header row the row is still
            consumed unless ``header`` is False/None.
        usecols: Column names, zero-based indexes, an Excel range such as
            ``"A:C"``, or a callable taking a column name.
        nrows: Stop after this many data rows.
        dtype: Passed to ``DataFrame.astype`` (pandas) or ``DataFrame.cast``
            (polars).
        engine: ``"pandas"``, ``"polars"`` or ``"auto"`` (pandas first).
        data_only: Read cached formula results instead of formula text.
        skiprows: Number of leading rows to skip, a sequence of row indexes, or
            a callable taking the row index and returning whether to skip it.
        index_col: Column name, zero-based index or a sequence (pandas only) to
            use as the DataFrame index.
        parse_dates: Column names/indexes to parse with ``pandas.to_datetime``,
            a mapping of column to format string, or True to try every string
            column (pandas only).
        converters: Mapping of column name/index to a callable applied to each
            non-missing cell.
        na_values: Values treated as missing: a scalar, a sequence, or a mapping
            of column name/index to scalar/sequence. Empty cells are always
            missing.
        dtype_backend: ``"numpy_nullable"`` or ``"pyarrow"`` (pandas only).
        chunksize: When set, return an iterator yielding DataFrames of at most
            this many rows for a single sheet (also see `iter_dataframes`).

    Examples:
        ```python
        from xlspy import read_dataframe

        frame = read_dataframe("report.xlsb", sheet_name="Sales")
        frames = read_dataframe("report.xlsx", sheet_name=None)
        for chunk in read_dataframe("big.xlsx", chunksize=10_000):
            print(chunk.shape)
        ```
    """
    _validate_frame_read_options(
        sheet_name=sheet_name,
        header=header,
        names=names,
        usecols=usecols,
        nrows=nrows,
        dtype=dtype,
        skiprows=skiprows,
        index_col=index_col,
        parse_dates=parse_dates,
        converters=converters,
        na_values=na_values,
        dtype_backend=dtype_backend,
        chunksize=chunksize,
    )
    chosen_engine = _frame_engine(engine)
    options: dict[str, Any] = {
        "header": header,
        "names": names,
        "usecols": usecols,
        "skiprows": skiprows,
        "nrows": nrows,
        "dtype": dtype,
        "dtype_backend": dtype_backend,
        "parse_dates": parse_dates,
        "index_col": index_col,
        "converters": converters,
        "na_values": na_values,
        "engine": chosen_engine,
        "data_only": data_only,
    }

    if chunksize is not None:
        single_sheet = cast(str | int, sheet_name)
        if isinstance(source, ExcelReader):
            return _iter_sheet_chunks(source, single_sheet, chunksize=chunksize, **options)

        def chunks_from_source() -> Iterator[Any]:
            with ExcelReader(source) as reader:
                yield from _iter_sheet_chunks(reader, single_sheet, chunksize=chunksize, **options)

        return chunks_from_source()

    def read_all(reader: ExcelReader) -> Any:
        sheet_names = reader.get_sheet_names()
        if isinstance(sheet_name, Sequence) and not isinstance(sheet_name, (str, bytes, bytearray)):
            return {key: _read_sheet(reader, _frame_sheet_name(sheet_names, key), **options) for key in sheet_name}
        if sheet_name is None:
            return {name: _read_sheet(reader, name, **options) for name in sheet_names}
        target = _frame_sheet_name(sheet_names, sheet_name)
        return _read_sheet(reader, target, **options)

    if isinstance(source, ExcelReader):
        return read_all(source)
    with ExcelReader(source) as reader:
        return read_all(reader)


def iter_dataframes(
    source: Any,
    sheet_name: str | int = 0,
    *,
    chunksize: int = 1000,
    header: bool | int | Sequence[str] | None = True,
    names: Sequence[str] | None = None,
    usecols: Any = None,
    nrows: int | None = None,
    dtype: Mapping[Any, Any] | None = None,
    engine: str = "auto",
    data_only: bool = True,
    skiprows: Any = None,
    index_col: Any = None,
    parse_dates: Any = False,
    converters: Mapping[Any, Any] | None = None,
    na_values: Any = None,
    dtype_backend: str | None = None,
) -> Iterator[Any]:
    """Iterate one worksheet as DataFrame chunks; see `read_dataframe`.

    ``chunksize`` rows are read per yielded DataFrame; the workbook is opened
    once and streamed, and an open `ExcelReader` stays open.
    """
    if isinstance(sheet_name, bool) or not isinstance(sheet_name, (str, int)):
        raise TypeError("iter_dataframes needs a single sheet name or index")
    result = read_dataframe(
        source,
        sheet_name,
        chunksize=chunksize,
        header=header,
        names=names,
        usecols=usecols,
        nrows=nrows,
        dtype=dtype,
        engine=engine,
        data_only=data_only,
        skiprows=skiprows,
        index_col=index_col,
        parse_dates=parse_dates,
        converters=converters,
        na_values=na_values,
        dtype_backend=dtype_backend,
    )
    return cast(Iterator[Any], result)
