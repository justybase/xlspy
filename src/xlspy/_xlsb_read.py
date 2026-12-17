"""Formula-aware, incremental XLSB rows (separate from the bulk native/Python path)."""

from __future__ import annotations

import datetime
import struct
from collections.abc import Iterable, Iterator
from typing import Any

from ._errors import CellError
from ._untrusted import check_column_span
from ._xlsb_formulas import FormulaContext, ERRORS, decode_formula, read_parsed
from ._xlsb_metadata import read_wide
from ._xlsb_table_part import table_catalog
from ._rows import rows_in_place
from .biff_reader import BiffReader
from .biff_utils import iter_record_payloads, iter_records_stream
from .excel_dates import serial_to_datetime
from .exceptions import InvalidFileError


def cached_cell(kind: int, payload: bytes, reader: Any) -> tuple[Any, bytes | None, int]:
    if len(payload) < 8:
        raise ValueError("truncated XLSB cell header")
    style = struct.unpack_from("<I", payload, 4)[0] & 0xFFFFFF
    formula_offset = None
    value: Any
    if kind == 1:
        value = None
    elif kind == 2:
        value = BiffReader._get_rk_number(payload, 8)
    elif kind in (3, 11):
        value = CellError("error:" + ERRORS.get(payload[8], "#VALUE!"))
        formula_offset = 11 if kind == 11 else None
    elif kind in (4, 10):
        value = payload[8] == 1  # only 1 is True, as in the row readers
        formula_offset = 11 if kind == 10 else None
    elif kind in (5, 9):
        value = struct.unpack_from("<d", payload, 8)[0]
        formula_offset = 18 if kind == 9 else None
    elif kind in (6, 8):
        value, offset = read_wide(payload, 8)
        formula_offset = offset + 2 if kind == 8 else None
    elif kind == 7:
        index = struct.unpack_from("<I", payload, 8)[0]
        value = reader._shared_string_array[index] if index < len(reader._shared_string_array) else None
    else:
        raise ValueError(f"unknown XLSB cell kind {kind}")
    if isinstance(value, float):
        if (
            style < len(reader._styles_cell_xfs_array)
            and reader._number_formats_type_dict.get(reader._styles_cell_xfs_array[style]["numFmtId"])
            is datetime.datetime
        ):
            value = _date_or_number(value, reader._date_1904)
        elif value.is_integer():
            value = int(value)
    return value, payload[formula_offset:] if formula_offset is not None else None, style


# Shortest body of a value cell (BrtCellBlank..BrtCellIsst, and the formula cells
# BrtFmlaString..BrtFmlaError) that is read; a shorter one, or a string whose
# characters overrun its record, is ignored, as by the native loader and the row readers.
_VALUE_CELL_MIN = {1: 8, 2: 12, 3: 9, 4: 9, 5: 16, 6: 12, 7: 12, 8: 12, 9: 16, 10: 9, 11: 9}
# Last zero-based row: a row record past it is refused (0xFFFFFFFF: no row).
_MAX_ROW_INDEX = 1048575


def _readable_value_cell(kind: int, payload: bytes) -> bool:
    if len(payload) < _VALUE_CELL_MIN[kind]:
        return False
    if kind in (6, 8):
        chars: int = struct.unpack_from("<I", payload, 8)[0]
        return chars * 2 + 12 <= len(payload)
    return True


def _date_or_number(serial: float, date_1904: bool) -> Any:
    """The datetime of a date-formatted serial; a serial outside the datetime
    range (NaN, infinite, past 9999) stays a number, as Excel shows it as ####."""
    try:
        return serial_to_datetime(serial, date_1904)
    except (ValueError, OverflowError):
        return int(serial) if serial.is_integer() else serial


def formula_groups(records: Iterable[tuple[int, bytes]]) -> dict[tuple[int, int], tuple[int, bytes]]:
    """Shared (0x1AB) and array (0x1AA) formula definitions by their master cell."""
    groups = {}
    for kind, payload in records:
        r1, r2, c1, c2 = struct.unpack_from("<IIII", payload)
        groups[(r1, c1)] = (kind, payload[17 if kind == 0x1AA else 16 :])
    return groups


def formula_text(
    formula: bytes,
    groups: dict[tuple[int, int], tuple[int, bytes]],
    context: FormulaContext,
    sheet_name: str,
    row: int,
    column: int,
) -> str | None:
    """The text (without ``=``) of a cell formula, or None for a member of an
    array formula other than its master cell, which keeps its cached value."""
    tokens, extra, _ = read_parsed(formula)
    if tokens[:1] == bytes((0x01,)):  # PtgExp: the cell belongs to a formula group
        if len(tokens) != 5 or len(extra) < 4:
            raise InvalidFileError("invalid XLSB shared/array formula reference")
        source = (struct.unpack("<I", tokens[1:])[0], struct.unpack_from("<I", extra)[0])
        if source not in groups:
            raise InvalidFileError("XLSB formula group definition was not found")
        group_kind, group_formula = groups[source]
        if group_kind == 0x1AA and (row, column) != source:
            return None
        formula = group_formula
    return decode_formula(formula, context, sheet=sheet_name, origin=(column, row))


def _row_record_index(payload: bytes) -> int | None:
    """The row index of a BrtRowHdr payload, or None when it is too short.

    A row past Excel's last is refused; 0xFFFFFFFF reads as -1 (no row)."""
    if len(payload) < 4:
        return None
    index = struct.unpack_from("<I", payload)[0]
    if index != 0xFFFFFFFF and index > _MAX_ROW_INDEX:
        raise InvalidFileError(f"XLSB row record has row index {index}, past the last row ({_MAX_ROW_INDEX})")
    return -1 if index == 0xFFFFFFFF else index


def _cell_column(kind: int, payload: bytes, previous_column: int) -> tuple[int, int, bytes] | None:
    """``(kind, column, payload)`` for a cell record, or None when too short.

    Records from 0x0C carry no column: the column is the previous one plus
    one, and the kind drops by 0xB to the explicit-column form."""
    if kind >= 0xC:
        if len(payload) < 4:
            return None
        column = previous_column + 1
        return kind - 0xB, column, struct.pack("<I", column) + payload
    if len(payload) < 8:
        return None
    return kind, struct.unpack_from("<I", payload)[0], payload


def _formula_context(reader: Any, data_only: bool) -> FormulaContext | None:
    if data_only:
        return None
    return FormulaContext(
        reader.get_sheet_names(),
        reader._archive.read("xl/workbook.bin"),
        reader.read_part,
        tables=lambda: table_catalog(reader._archive.namelist(), reader.read_part),
    )


class _IndexedRowScan:
    """The record scan of one `iter_xlsb_indexed_rows` pass, with its state."""

    def __init__(
        self,
        reader: Any,
        sheet_name: str,
        context: FormulaContext | None,
        *,
        data_only: bool,
        with_styles: bool,
    ) -> None:
        self.reader = reader
        self.sheet_name = sheet_name
        self.context = context
        self.data_only = data_only
        self.with_styles = with_styles
        self.groups: dict[Any, Any] = {}
        self.current_row: int | None = None
        self.cells: list[Any] = []
        self.previous_column = -1

    def cell_value(self, column: int, value: Any, formula: bytes | None) -> Any:
        if formula is None or self.data_only:
            return value
        if self.context is None or self.current_row is None:
            return value
        text = formula_text(formula, self.groups, self.context, self.sheet_name, self.current_row, column)
        return value if text is None else "=" + text

    def finish(self) -> tuple[int, list[Any]]:
        if self.current_row is None:
            raise ValueError("XLSB row end without a row")
        # Formula groups follow their master cell, so decode at row end.
        if self.with_styles:
            return self.current_row + 1, [
                (column, self.cell_value(column, value, formula), style) for column, value, formula, style in self.cells
            ]
        return self.current_row + 1, [
            (column, self.cell_value(column, value, formula)) for column, value, formula, _style in self.cells
        ]

    def scan(self, source: Iterable[tuple[int, bytes]]) -> Iterator[tuple[int, list[Any]]]:
        in_data = False
        for kind, payload in source:
            if kind == 0x91:
                in_data = True
            elif kind == 0x92:
                break
            elif in_data and kind == 0:
                # A row record too short for its index is ignored: its cells
                # stay in the row before (as in the native loader).
                index = _row_record_index(payload)
                if index is None:
                    continue
                if self.current_row is not None and self.current_row >= 0:
                    yield self.finish()
                self.current_row = index  # -1: no row, its cells are skipped
                self.cells = []
                self.previous_column = -1
            elif in_data and 1 <= kind <= 0x12:
                if self.current_row is None or self.current_row < 0:
                    continue
                resolved = _cell_column(kind, payload, self.previous_column)
                if resolved is None:
                    continue
                kind, column, payload = resolved
                if not 0 <= column < 16384:
                    raise InvalidFileError("XLSB column exceeds Excel limits")
                self.previous_column = column
                if kind in _VALUE_CELL_MIN and not _readable_value_cell(kind, payload):
                    continue
                value, formula, style = cached_cell(kind, payload, self.reader)
                self.cells.append((column, value, formula, style))
            elif in_data and kind in (0x1AA, 0x1AB) and not self.data_only:
                self.groups.update(formula_groups([(kind, payload)]))
        if self.current_row is not None and self.current_row >= 0:
            yield self.finish()


def iter_xlsb_indexed_rows(
    reader: Any,
    sheet_name: str,
    *,
    data_only: bool = True,
    data: bytes | None = None,
    with_styles: bool = False,
) -> Iterator[Any]:
    """Yield ``(row_number, [(column, value), ...])`` for every BrtRowHdr, with
    1-based rows and 0-based columns; formulas are decoded when not data_only.
    With ``with_styles`` the cells are ``(column, value, style_id)``."""
    path = None
    if data is None:
        path = reader._sheet_part(sheet_name)
        if path is None:
            return  # a chartsheet: no cells
    scan = _IndexedRowScan(
        reader, sheet_name, _formula_context(reader, data_only), data_only=data_only, with_styles=with_styles
    )
    if data is not None:
        yield from scan.scan(iter_record_payloads(data))
        return
    with reader._archive.open(path) as stream:
        yield from scan.scan((record.record_id, payload) for record, payload in iter_records_stream(stream))


def sheet_dimension(reader: Any, sheet_name: str) -> tuple[int, int, int, int] | None:
    """Return ``(min_col, min_row, max_col, max_row)`` (1-based) from BrtWsDim,
    or None when the sheet has no usable dimension record."""
    path = reader._sheet_part(sheet_name)
    if path is None:
        return None
    with reader._archive.open(path) as stream:
        for record, payload in iter_records_stream(stream):
            if record.record_id == 0x94 and len(payload) >= 16:
                r1, r2, c1, c2 = struct.unpack_from("<IIII", payload)
                # XlsbWriter before 0.11 stored an A1:A1 placeholder whatever the
                # data; a sheet that really is A1:A1 reads the same when unsized.
                if (r1, r2, c1, c2) != (0, 0, 0, 0) and r1 <= r2 < 1048576 and c1 <= c2 < 16384:
                    return c1 + 1, r1 + 1, c2 + 1, r2 + 1
                return None
            if record.record_id == 0x91:
                return None
    return None


def read_xlsb_rows(reader: Any, sheet_name: str, *, data_only: bool = True) -> Iterator[Any]:
    """Yield rows with each value at its own position, as the bulk reader and XLSX."""

    def checked() -> Iterator[Any]:
        for row_number, cells in iter_xlsb_indexed_rows(reader, sheet_name, data_only=data_only):
            if cells:
                check_column_span(0, max(column for column, _ in cells))
            yield row_number, cells

    return rows_in_place(checked())
