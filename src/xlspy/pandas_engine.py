"""Optional pandas Excel engine (``engine="xlspy"``) for XLSX and XLSB.

Importing this module, or calling ``xlspy.register_pandas()``, registers the
``"xlspy"`` reader and writer with pandas.  ``pd.read_excel``,
``pd.ExcelFile``, ``DataFrame.to_excel`` and ``pd.ExcelWriter`` can then use
``.xlsx`` and ``.xlsb`` workbooks:

    import pandas as pd
    import xlspy

    xlspy.register_pandas()
    df = pd.read_excel("report.xlsb", engine="xlspy", sheet_name=None)
    df.to_excel("copy.xlsb", engine="xlspy")

``import xlspy`` never imports pandas; pandas is only loaded when this module
is imported explicitly or when ``register_pandas()`` is called.
"""

from __future__ import annotations

import datetime
import io
import os
from collections.abc import Iterable, Iterator, Mapping
from dataclasses import dataclass, field, replace
from typing import Any, cast

import numpy as np
import pandas as pd
from pandas.io.excel import ExcelWriter, register_writer
from pandas.io.excel._base import BaseExcelReader, ExcelFile

from ._dataframe_rows import _MISSING, _normalize_cell
from .reader import ExcelReader
from .styles import Alignment, Border, Font, PatternFill, Protection, Side, Style, merge_styles
from .writer import XlsbWriter
from .xlsx_writer import XlsxWriter

_PANDAS_ENGINE = "xlspy"
_PANDAS_WRITERS: dict[str, Any] = {"xlsx": XlsxWriter, "xlsb": XlsbWriter}
_PANDAS_ALIGNMENT_KEYS = (
    "horizontal",
    "vertical",
    "wrap_text",
    "shrink_to_fit",
    "indent",
    "text_rotation",
    "relative_indent",
    "justify_last_line",
    "reading_order",
)
_PANDAS_FONT_KEYS = (
    "name",
    "size",
    "bold",
    "italic",
    "underline",
    "strike",
    "color",
    "family",
    "charset",
    "scheme",
    "vertAlign",
    "outline",
    "shadow",
    "condense",
    "extend",
)


def _pandas_column_letters(index: int) -> str:
    """Convert a zero-based column index to its Excel letters."""
    letters = ""
    index += 1
    while index:
        index, remainder = divmod(index - 1, 26)
        letters = chr(65 + remainder) + letters
    return letters


def _pandas_cell_ref(row: int, col: int) -> str:
    """Convert zero-based row/column coordinates to an A1 reference."""
    return f"{_pandas_column_letters(col)}{row + 1}"


def _pandas_freeze_ref(freeze_panes: Any) -> str:
    """Convert pandas' ``(rows, columns)`` freeze-panes tuple to an A1 cell."""
    if (
        not isinstance(freeze_panes, (tuple, list))
        or len(freeze_panes) != 2
        or any(not isinstance(item, int) or isinstance(item, bool) for item in freeze_panes)
    ):
        raise ValueError("freeze_panes must be of form (row, column) where row and column are integers")
    rows, cols = freeze_panes
    if rows < 0 or cols < 0:
        raise ValueError("freeze_panes coordinates must be non-negative")
    return _pandas_cell_ref(rows, cols)


def _pandas_target_format(path: Any, requested: Any) -> str:
    """Choose ``xlsx`` or ``xlsb`` from the engine option or the path extension."""
    if requested is not None and requested not in _PANDAS_WRITERS:
        raise ValueError("format must be 'xlsx' or 'xlsb'")
    if isinstance(path, (str, bytes, os.PathLike)):
        suffix = os.path.splitext(os.fsdecode(os.fspath(path)))[1].lower()
        if suffix not in (".xlsx", ".xlsb"):
            raise ValueError(f"Invalid extension for engine '{_PANDAS_ENGINE}': '{suffix.lstrip('.')}'")
        extension_format = suffix[1:]
        if requested is not None and requested != extension_format:
            raise ValueError(f"format {requested!r} does not match the file extension {suffix!r}")
        return extension_format
    return requested if requested is not None else "xlsx"


def _pandas_handles(writer: Any) -> Any:
    """Pandas' file handles object (``_handles`` on 3.x, ``handles`` on 2.x)."""
    handles = getattr(writer, "_handles", None)
    return handles if handles is not None else getattr(writer, "handles", None)


def _pandas_writer_handle(writer: Any) -> Any:
    """The binary file object pandas opened for a writer."""
    return getattr(_pandas_handles(writer), "handle", None)


def _pandas_style_color(value: Any) -> str | None:
    """A pandas style colour (hex string or ``{"rgb": ...}``) as ``RRGGBB``/``AARRGGBB``."""
    if isinstance(value, Mapping):
        value = value.get("rgb")
    if not isinstance(value, str):
        return None
    cleaned = value.removeprefix("#").upper()
    if len(cleaned) in (6, 8) and all(character in "0123456789ABCDEF" for character in cleaned):
        return cleaned
    return None


def _pandas_number_format_part(data: Any) -> str | None:
    if isinstance(data, str):
        return data or None
    if isinstance(data, Mapping):
        code = data.get("format_code")
        return code if isinstance(code, str) and code else None
    return None


def _pandas_font_part(data: Any) -> Font | None:
    if not isinstance(data, Mapping):
        return None
    kwargs: dict[str, Any] = {}
    for key in _PANDAS_FONT_KEYS:
        value = data.get(key)
        if value is None:
            continue
        if key == "color":
            value = _pandas_style_color(value)
            if value is None:
                continue
        elif key in ("bold", "italic", "strike", "outline", "shadow", "condense", "extend") and not isinstance(
            value, bool
        ):
            value = bool(value)
        kwargs[key] = value
    return Font(**kwargs) if kwargs else None


def _pandas_fill_part(data: Any) -> PatternFill | None:
    if not isinstance(data, Mapping):
        return None
    fill_type = data.get("patternType") or data.get("patterntype") or data.get("fill_type")
    start_color = _pandas_style_color(data.get("fgColor") or data.get("start_color"))
    end_color = _pandas_style_color(data.get("bgColor") or data.get("end_color"))
    if fill_type in (None, "none") and start_color is None and end_color is None:
        return None
    kwargs: dict[str, Any] = {}
    if isinstance(fill_type, str):
        kwargs["fill_type"] = fill_type
    if start_color is not None:
        kwargs["start_color"] = start_color
    if end_color is not None:
        kwargs["end_color"] = end_color
    return PatternFill(**kwargs) if kwargs else None


def _pandas_border_side(data: Any) -> Side | None:
    if isinstance(data, str):
        return None if data == "none" else Side(style=data)
    if not isinstance(data, Mapping):
        return None
    style = data.get("style")
    if not isinstance(style, str) or style == "none":
        return None
    return Side(style=style, color=_pandas_style_color(data.get("color")))


def _pandas_border_part(data: Any) -> Border | None:
    if not isinstance(data, Mapping):
        return None
    sides: dict[str, Side | None] = {
        name: _pandas_border_side(data.get(name)) for name in ("left", "right", "top", "bottom", "diagonal")
    }
    if all(side is None for side in sides.values()):
        return None
    return Border(
        left=sides["left"],
        right=sides["right"],
        top=sides["top"],
        bottom=sides["bottom"],
        diagonal=sides["diagonal"],
    )


def _pandas_alignment_part(data: Any) -> Alignment | None:
    if not isinstance(data, Mapping):
        return None
    kwargs = {key: data[key] for key in _PANDAS_ALIGNMENT_KEYS if data.get(key) is not None}
    return Alignment(**kwargs) if kwargs else None


def _pandas_protection_part(data: Any) -> Protection | None:
    if not isinstance(data, Mapping):
        return None
    kwargs = {key: data[key] for key in ("locked", "hidden") if isinstance(data.get(key), bool)}
    return Protection(**kwargs) if kwargs else None


def _pandas_style_from_excel(style: Any) -> Style | None:
    """Convert a pandas ``ExcelCell.style`` dict into an xlspy `Style`."""
    if not isinstance(style, Mapping):
        return None
    font = _pandas_font_part(style.get("font"))
    fill = _pandas_fill_part(style.get("fill"))
    border = _pandas_border_part(style.get("border"))
    alignment = _pandas_alignment_part(style.get("alignment"))
    protection = _pandas_protection_part(style.get("protection"))
    number_format = _pandas_number_format_part(style.get("number_format"))
    if all(part is None for part in (font, fill, border, alignment, protection, number_format)):
        return None
    return Style(
        number_format=number_format,
        font=font,
        fill=fill,
        border=border,
        alignment=alignment,
        protection=protection,
    )


def _pandas_cached_style(style: Any, cache: dict[int, tuple[Any, Style | None]]) -> Style | None:
    if not style:
        return None
    key = id(style)
    entry = cache.get(key)
    if entry is not None and entry[0] is style:
        return entry[1]
    converted = _pandas_style_from_excel(style)
    cache[key] = (style, converted)
    return converted


def _pandas_cell_value(value: Any, date_format: str | None, datetime_format: str | None) -> tuple[Any, str | None]:
    """Convert one pandas cell value and return its default date format, if any."""
    if value is None or value is pd.NaT or value is pd.NA:
        return None, None
    if isinstance(value, datetime.datetime):
        converted = value.to_pydatetime() if hasattr(value, "to_pydatetime") else value
        return converted, datetime_format
    if isinstance(value, datetime.date):
        return value, date_format
    normalized = _normalize_cell(value, pd, np)
    if normalized is _MISSING:
        return None, None
    if isinstance(normalized, str):
        return (None, None) if normalized == "" else (normalized, None)
    if isinstance(normalized, datetime.datetime):
        return normalized, datetime_format
    if isinstance(normalized, datetime.date):
        return normalized, date_format
    return normalized, None


def _pandas_styled_value(
    value: Any,
    fmt: str | None,
    style: Style | None,
    cache: dict[tuple[Style, str], Style],
) -> Any:
    """Attach the cell's pandas style and default date format to its value."""
    if style is None:
        return (value, fmt) if fmt is not None and value is not None else value
    if fmt is not None and style.number_format is None:
        key = (style, fmt)
        combined = cache.get(key)
        if combined is None:
            combined = replace(style, number_format=fmt)
            cache[key] = combined
        style = combined
    return (value, style)


@dataclass
class _PandasSheetBuffer:
    """Cells received from pandas, spooled until the workbook is saved."""

    name: str
    cells: dict[int, dict[int, Any]] = field(default_factory=dict)
    merges: list[str] = field(default_factory=list)
    seen_merges: set[str] = field(default_factory=set)
    max_row: int = -1
    max_col: int = -1
    freeze_panes: str | None = None
    auto_filter_ref: str | None = None

    def add_cell(self, row: int, col: int, value: Any) -> None:
        if row > self.max_row:
            self.max_row = row
        if col > self.max_col:
            self.max_col = col
        self.cells.setdefault(row, {})[col] = value

    def add_merge(self, first_row: int, first_col: int, last_row: int, last_col: int) -> None:
        ref = f"{_pandas_cell_ref(first_row, first_col)}:{_pandas_cell_ref(last_row, last_col)}"
        if ref not in self.seen_merges:
            self.seen_merges.add(ref)
            self.merges.append(ref)
        self.max_row = max(self.max_row, last_row)
        self.max_col = max(self.max_col, last_col)

    def rows(self) -> Iterator[list[Any]]:
        width = self.max_col + 1
        for row_index in range(self.max_row + 1):
            row = self.cells.get(row_index)
            if row is None:
                yield []
                continue
            values: list[Any] = [None] * width
            for col_index, value in row.items():
                values[col_index] = value
            yield values


class XlspyExcelWriter(ExcelWriter):
    """Pandas Excel writer (``engine="xlspy"``) for ``.xlsx`` and ``.xlsb``.

    Pandas formats the cells (headers, indexes, MultiIndex, merges, date
    formats, ``freeze_panes``, autofilter and ``Styler`` styles); xlspy writes
    the workbook.  ``engine_kwargs`` accepts the underlying writer options
    (``compression_level``, ``use_shared_strings``, ``spool_max_bytes`` and the
    ``strings_to_*`` / ``nan_inf_to_errors`` flags) and, for file-like targets,
    ``format="xlsx"`` or ``format="xlsb"``.  ``mode="a"`` opens an existing
    workbook through xlspy's loaded-workbook model, preserving its other parts,
    and honours pandas' ``if_sheet_exists`` policies (``error``, ``new``,
    ``replace``, ``overlay``).
    """

    _engine = "xlspy"
    _supported_extensions = (".xlsx", ".xlsb")

    def __init__(
        self,
        path: Any,
        engine: Any = None,
        date_format: str | None = None,
        datetime_format: str | None = None,
        mode: str = "w",
        storage_options: Any = None,
        if_sheet_exists: Any = None,
        engine_kwargs: Mapping[str, Any] | None = None,
        **kwargs: Any,
    ) -> None:
        options = dict(engine_kwargs or {})
        options.update(kwargs)
        if mode not in ("w", "a"):
            raise ValueError("mode must be 'w' or 'a'")
        requested_format = options.pop("format", None)
        chosen_format = _pandas_target_format(path, requested_format)
        if mode == "a" and options:
            names = ", ".join(sorted(options))
            raise TypeError(f"xlspy writer option(s) not supported in append mode: {names}")
        super().__init__(
            path,
            engine=engine,
            date_format=date_format,
            datetime_format=datetime_format,
            mode=mode,
            storage_options=storage_options,
            if_sheet_exists=if_sheet_exists,
        )
        self._pandas_sheets: dict[str, _PandasSheetBuffer] = {}
        self._pandas_date_format: str | None = self.date_format
        self._pandas_datetime_format: str | None = self.datetime_format
        self._pandas_handle = _pandas_writer_handle(self)
        self._pandas_append = mode == "a"
        self._book: Any
        try:
            if self._pandas_append:
                # Append mode edits a loaded workbook through the public model API;
                # importing the facade keeps this optional adapter out of the model layer.
                from . import load_workbook

                source: Any = path if isinstance(path, (str, bytes, os.PathLike)) else self._pandas_handle
                loader = cast(Any, load_workbook)
                self._book = loader(source)
            else:
                writer_cls = _PANDAS_WRITERS[chosen_format]
                self._book = writer_cls(self._pandas_handle, **options)
                self._book.__enter__()
        except BaseException:
            handles = _pandas_handles(self)
            close = getattr(handles, "close", None)
            if close is not None:
                close()
            raise
        self._pandas_saved = False

    @property
    def book(self) -> Any:
        """The underlying xlspy writer, or the loaded `Workbook` in append mode."""
        return self._book

    @property
    def sheets(self) -> dict[str, Any]:
        """Sheet names received so far, mapped to their internal cell buffers."""
        return dict.fromkeys(self._pandas_sheets)

    def _write_cells(
        self,
        cells: Iterable[Any],
        sheet_name: str | None = None,
        startrow: int = 0,
        startcol: int = 0,
        freeze_panes: tuple[int, int] | None = None,
        autofilter_range: str | None = None,
    ) -> None:
        name = self._get_sheet_name(sheet_name)
        self._cur_sheet = name
        buffer = self._pandas_sheets.get(name)
        if buffer is None:
            buffer = _PandasSheetBuffer(name)
            self._pandas_sheets[name] = buffer
        if freeze_panes is not None:
            buffer.freeze_panes = _pandas_freeze_ref(freeze_panes)
        if autofilter_range is not None:
            buffer.auto_filter_ref = autofilter_range
        raw_style_cache: dict[int, tuple[Any, Style | None]] = {}
        combined_style_cache: dict[tuple[Style, str], Style] = {}
        for cell in cells:
            row = startrow + cell.row
            col = startcol + cell.col
            value, fmt = _pandas_cell_value(cell.val, self._pandas_date_format, self._pandas_datetime_format)
            style = _pandas_cached_style(cell.style, raw_style_cache)
            buffer.add_cell(row, col, _pandas_styled_value(value, fmt, style, combined_style_cache))
            if cell.mergestart is not None and cell.mergeend is not None:
                buffer.add_merge(row, col, startrow + cell.mergestart, startcol + cell.mergeend)

    def _discard_book(self) -> None:
        try:
            self._book.close()
        except Exception:
            pass

    def _append_target(self, workbook: Any, name: str) -> Any:
        existing = next(
            (title for title in workbook.sheetnames if title.casefold() == name.casefold()),
            None,
        )
        if existing is None:
            return workbook.create_sheet(name)
        policy = self._if_sheet_exists
        if policy == "error":
            raise ValueError(f"Sheet '{name}' already exists and if_sheet_exists is set to 'error'.")
        if policy == "new":
            return workbook.create_sheet()
        if policy == "overlay":
            return workbook[existing]
        if policy == "replace":
            old = workbook[existing]
            index = workbook.index(old)
            workbook.remove(old)
            return workbook.create_sheet(name, index=index)
        raise ValueError(f"'{policy}' is not valid for if_sheet_exists.")

    def _apply_buffer_to_sheet(self, worksheet: Any, buffer: _PandasSheetBuffer) -> None:
        for row_index, row in buffer.cells.items():
            for col_index, item in row.items():
                cell = worksheet.cell(row=row_index + 1, column=col_index + 1)
                if isinstance(item, tuple) and len(item) == 2 and isinstance(item[1], (str, Style)):
                    value, overlay = item
                else:
                    value, overlay = item, None
                cell.value = value
                if isinstance(overlay, str):
                    cell.number_format = overlay
                elif overlay is not None:
                    cell.style = merge_styles(cell.style, overlay)
        existing_merges = {str(item) for item in worksheet.merged_cell_ranges}
        for ref in buffer.merges:
            if ref not in existing_merges:
                worksheet.merge_cells(ref)
        if buffer.freeze_panes is not None:
            worksheet.freeze_panes = buffer.freeze_panes
        if buffer.auto_filter_ref is not None:
            worksheet.auto_filter = buffer.auto_filter_ref

    def _save_append(self) -> None:
        staged = io.BytesIO()
        try:
            for buffer in self._pandas_sheets.values():
                worksheet = self._append_target(self._book, buffer.name)
                self._apply_buffer_to_sheet(worksheet, buffer)
            self._book.save(staged)
            data = staged.getvalue()
            self._pandas_handle.seek(0)
            self._pandas_handle.truncate(0)
            self._pandas_handle.write(data)
            flush = getattr(self._pandas_handle, "flush", None)
            if flush is not None:
                flush()
        finally:
            staged.close()
            try:
                self._book.close()
            except Exception:
                pass
        self._pandas_saved = True

    def _save_streaming(self) -> None:
        try:
            for buffer in self._pandas_sheets.values():
                self._book.add_sheet(buffer.name)
                options: dict[str, Any] = {}
                if buffer.merges:
                    options["merges"] = buffer.merges
                if buffer.freeze_panes is not None:
                    options["freeze_panes"] = buffer.freeze_panes
                if buffer.auto_filter_ref is not None:
                    options["auto_filter_ref"] = buffer.auto_filter_ref
                self._book.write_sheet(buffer.rows(), **options)
            self._book.save()
        except BaseException:
            self._discard_book()
            raise
        try:
            if hasattr(self._pandas_handle, "seek"):
                self._pandas_handle.seek(0)
            if hasattr(self._pandas_handle, "truncate"):
                self._pandas_handle.truncate(0)
        except (OSError, ValueError, AttributeError):
            pass
        self._book.close()
        self._pandas_saved = True

    def _close_handles(self) -> None:
        """Close pandas' file handles when saving fails (``ExcelWriter.close`` skips it)."""
        handles = _pandas_handles(self)
        close = getattr(handles, "close", None)
        if close is not None:
            try:
                close()
            except Exception:
                pass

    def _save(self) -> None:
        if self._pandas_saved:
            return
        try:
            if self._pandas_append:
                self._save_append()
                return
            self._save_streaming()
        except BaseException:
            self._close_handles()
            raise


_PANDAS_READER_OPTIONS = frozenset({"data_only", "errors"})


def _pandas_sheet_value(value: Any) -> Any:
    """Convert one xlspy cell value to the shape pandas' parser expects."""
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer() and abs(value) <= 9_007_199_254_740_992:
        return int(value)
    return value


class XlspyExcelReader(BaseExcelReader):
    """Pandas excel reader (``engine="xlspy"``) for ``.xlsx``, ``.xlsm`` and ``.xlsb``.

    Pandas handles the parsing options (``sheet_name``, ``header``, ``usecols``,
    ``na_values``, ``parse_dates``, ``converters``, ``dtype_backend`` and the
    rest); xlspy supplies the sheet rows.  ``engine_kwargs`` accepts
    ``data_only=False`` to read formula text and ``errors="openpyxl"`` to
    return plain error text.
    """

    def __init__(
        self,
        filepath_or_buffer: Any,
        storage_options: Any = None,
        engine_kwargs: Mapping[str, Any] | None = None,
    ) -> None:
        kwargs = dict(engine_kwargs or {})
        unknown = sorted(set(kwargs) - _PANDAS_READER_OPTIONS)
        if unknown:
            raise TypeError(f"unexpected xlspy reader option(s): {', '.join(unknown)}")
        data_only = kwargs.get("data_only", True)
        if not isinstance(data_only, bool):
            raise TypeError("data_only must be a bool")
        errors = kwargs.get("errors", "legacy")
        if errors not in ("legacy", "openpyxl"):
            raise ValueError("errors must be 'legacy' or 'openpyxl'")
        self._xlspy_data_only: bool = data_only
        self._xlspy_errors: str = errors
        super().__init__(filepath_or_buffer, storage_options=storage_options, engine_kwargs=kwargs)

    @property
    def _workbook_class(self) -> type[ExcelReader]:
        return ExcelReader

    def load_workbook(self, filepath_or_buffer: Any, engine_kwargs: dict[str, Any]) -> ExcelReader:
        reader = ExcelReader(errors=self._xlspy_errors)
        reader.open(filepath_or_buffer)
        return reader

    @property
    def sheet_names(self) -> list[str]:
        return [str(name) for name in self.book.get_sheet_names()]

    def get_sheet_by_name(self, name: str) -> str:
        self.raise_if_bad_sheet_by_name(name)
        return name

    def get_sheet_by_index(self, index: int) -> str:
        self.raise_if_bad_sheet_by_index(index)
        try:
            return self.sheet_names[index]
        except IndexError:
            raise IndexError(f"Worksheet index {index} is invalid, {len(self.sheet_names)} worksheets found") from None

    def get_sheet_data(self, sheet: Any, rows: int | None = None) -> list[list[Any]]:
        data: list[list[Any]] = []
        last_nonempty = -1
        for row in self.book.get_rows(str(sheet), data_only=self._xlspy_data_only):
            if rows is not None and len(data) >= rows:
                break
            converted = [_pandas_sheet_value(value) for value in row]
            while converted and converted[-1] == "":
                converted.pop()
            if converted:
                last_nonempty = len(data)
            data.append(converted)
        if last_nonempty < 0:
            return []
        data = data[: last_nonempty + 1]
        width = max(len(row) for row in data)
        if any(len(row) < width for row in data):
            data = [row + [""] * (width - len(row)) for row in data]
        return data


def register_pandas_engine() -> None:
    """Register the ``xlspy`` Excel reader and writer engines with pandas (idempotent)."""
    register_writer(XlspyExcelWriter)
    engines = ExcelFile._engines
    if isinstance(engines, dict):
        engines[_PANDAS_ENGINE] = XlspyExcelReader
    else:
        ExcelFile._engines = {**engines, _PANDAS_ENGINE: XlspyExcelReader}


register_pandas_engine()
