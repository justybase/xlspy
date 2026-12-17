"""Pivot tables as BIFF12 parts: the XLSB form of ``pivots.py``.

The layout was mapped from pivot tables Excel saved as XLSB (one option at a
time, with the cache saved without records and set to refresh on open), so the
fixed bytes below are Excel's own. Two parts per pivot:

* ``xl/pivotCache/pivotCacheDefinitionN.bin``: the source (a table), then one
  BrtBeginPCDField per source column. A field's BrtBeginPCDFAtbl holds its
  type flags and, for a numeric or date field, the range; an axis field lists
  its shared items after it (BrtPCDIString 0x18, BrtPCDINumber 0x15,
  BrtPCDIBoolean 0x16, BrtPCDIError 0x17 for NaN/inf, BrtPCDIDatetime 0x19 and
  BrtPCDIMissing 0x14).
* ``xl/pivotTables/pivotTableN.bin``: BrtBeginSXView, the location, one
  BrtBeginSXVD per source column (its axis, and the items of an axis field),
  the row and column field lists, the row and column items (BrtBeginSXLI),
  the page fields (BrtBeginSXPI) and the data fields (BrtBeginSXDI).

The workbook lists each cache by id in BrtBeginPivotCacheIDs, which follows
BrtCalcProp and comes before BrtFileRecover.
"""

from __future__ import annotations

import struct
import uuid
from datetime import date, datetime
from typing import Any

from ._xlsb_metadata import read_wide, records, replace_records, wide_string
from .biff_utils import build_record
from .excel_dates import datetime_to_serial
from .pivots import _BLANK, PivotRender, _is_number, _sort_key, _Stats
from .refs import column_label, parse_cell_range

CT_PIVOT_TABLE_BIN = "application/vnd.ms-excel.pivotTable"
CT_PIVOT_CACHE_BIN = "application/vnd.ms-excel.pivotCacheDefinition"

_AC_BEGIN, _AC_END, _UID = 0x25, 0x26, 0x0C00
_FRT_BEGIN, _FRT_END = 0x23, 0x24

# Cache definition records.
_CACHE_DEF, _END_CACHE_DEF = 0xB3, 0xB4
_FIELDS, _END_FIELDS = 0xB5, 0xB6
_FIELD, _END_FIELD = 0xB7, 0xB8
_SOURCE, _END_SOURCE = 0xB9, 0xBA
_SOURCE_RANGE, _END_SOURCE_RANGE = 0xBB, 0xBC
_FIELD_ITEMS, _END_FIELD_ITEMS = 0xBD, 0xBE
_FIELD_GROUP = 0xDB  # BrtBeginPCDFGroup: grouping metadata inside a cache field
_ITEM_MISSING, _ITEM_NUMBER, _ITEM_BOOLEAN, _ITEM_ERROR, _ITEM_STRING, _ITEM_DATE = 0x14, 0x15, 0x16, 0x17, 0x18, 0x19
_ITEM_RECORD_IDS = frozenset((_ITEM_MISSING, _ITEM_NUMBER, _ITEM_BOOLEAN, _ITEM_ERROR, _ITEM_STRING, _ITEM_DATE))
_ERR_NUM = 0x24  # the BIFF error code Excel maps a non-finite number to (#NUM!)

# BrtBeginPCDField flags: fLoadFmla (bit G, the low bit of the second byte)
# marks a calculated cache field, whose formula follows the field name.
_FIELD_LOAD_FORMULA = 0x01
_CALCULATED_CACHE_FIELD = "calculated cache fields are not editable"
_GROUPED_CACHE_FIELD = "grouped cache fields are not editable"

# Pivot table records.
_VIEW, _END_VIEW = 0x118, 0x13B
_LOCATION, _END_LOCATION = 0x13A, 0x139
_VDS, _END_VDS = 0x11F, 0x120
_VD, _END_VD = 0x11D, 0x11E
_VIS, _END_VIS = 0x11B, 0x11C
_VI, _END_VI = 0x11A, 0x119
_ROW_FIELDS, _END_ROW_FIELDS = 0x135, 0x136
_COL_FIELDS, _END_COL_FIELDS = 0x137, 0x138
_ROW_ITEMS, _END_ROW_ITEMS = 0x12B, 0x12C
_COL_ITEMS, _END_COL_ITEMS = 0x12D, 0x12E
_LI, _END_LI = 0x129, 0x12A
_LI_INDEXES, _END_LI_INDEXES = 0x184, 0x185
_PIS, _END_PIS = 0x123, 0x124
_PI, _END_PI = 0x121, 0x122
_DIS, _END_DIS = 0x127, 0x128
_DI, _END_DI = 0x125, 0x126
_STYLE = 0x201

# Workbook records.
_CACHE_IDS, _END_CACHE_IDS = 0x180, 0x181
_CACHE_ID, _END_CACHE_ID = 0x182, 0x183

_AC_HEADER = bytes.fromhex("010000100080")
# BrtBeginSXView up to idCache: the flags Excel writes for a new pivot (grand
# totals on, compact and outline layout, headers shown) and the version bytes.
_VIEW_PREFIX = bytes.fromhex("08414000f2650b20df02000002000803ffffffff0100000000000000")
# Excel's "Autofit column widths on update" (PivotTable.HasAutoFormat, the XLSX
# useAutoFormatting attribute). Found by saving the same pivot from Excel with the
# setting on and off: only this bit of BrtBeginSXView differs (byte 5, mask 0x01).
_AUTOFORMAT_BYTE, _AUTOFORMAT_MASK = 5, 0x01


def _view_prefix(autofit_columns: bool) -> bytes:
    prefix = bytearray(_VIEW_PREFIX)
    if autofit_columns:
        prefix[_AUTOFORMAT_BYTE] |= _AUTOFORMAT_MASK
    else:
        prefix[_AUTOFORMAT_BYTE] &= ~_AUTOFORMAT_MASK & 0xFF
    return bytes(prefix)


# BrtBeginSXVD after its axis byte, and BrtBeginPCDField before the name.
_VD_TAIL = bytes.fromhex("010010000000005fa104000a000000ffffffff")
_FIELD_PREFIX = bytes.fromhex("04000000") + bytes(16)
_REFRESHED_DATE = 45000.0  # a fixed date: the pivot refreshes when the file opens
_REFRESHED_BY = "xlspy"
_CACHE_FLAGS = bytes.fromhex("08030814ffffffff")
_PAGE_ITEM_TAIL = bytes.fromhex("fe001000ffffffff00")
_STYLE_FLAGS = 0x0033

# Extension blocks Excel writes after the data fields (the hide-values-row
# setting lives in them) and after the cache fields.
_VIEW_TAIL = (
    build_record(_FRT_BEGIN, bytes.fromhex("020e0000"))
    + build_record(0x426, bytes(9) + b"\xff" * 12)
    + build_record(0x427)
    + build_record(_FRT_END)
    + build_record(_FRT_BEGIN, bytes.fromhex("03110000"))
    + build_record(0x1388, bytes.fromhex("010100"))
    + build_record(0x1389)
    + build_record(_FRT_END)
)


def _cache_tail(pivot_cache_id: int = 0) -> bytes:
    """The cache tail; its 0x42A record carries the pivotCacheId slicers bind to (0 without any)."""
    return (
        build_record(_FRT_BEGIN, bytes.fromhex("020e0000"))
        + build_record(0x42A, bytes(5) + struct.pack("<I", pivot_cache_id))
        + build_record(0x42B)
        + build_record(_FRT_END)
        + build_record(_FRT_BEGIN, bytes.fromhex("54000200"))
        + build_record(0x1421, b"\x01")
        + build_record(_FRT_END)
    )


_AXIS_ROW, _AXIS_COL, _AXIS_PAGE, _AXIS_DATA = 0x01, 0x02, 0x04, 0x08
_XLSB_SUBTOTAL_CODES = {"sum": 0, "count": 1, "average": 2, "max": 3, "min": 4}
_DISPLAY_GRAND = 0x0D  # BrtBeginSXLI item type of a grand total

# BrtBeginPCDFAtbl type flags (read off Excel's files, one type at a time):
# 0x0001 semi-mixed (stringlike or blank present), 0x0002 non-date, 0x0004 date,
# 0x0008 string, 0x0010 blank, 0x0020 mixed (more than one value category),
# 0x0040 number, 0x0080 integer, 0x0100 a min/max range follows, 0x0400 base.
# Booleans and error items (NaN/inf) count as the string category, and the
# number bits are only set on a field without dates (its range is the dates').
_BASE, _NON_DATE, _STRING, _BLANK_FLAG = 0x0400, 0x0002, 0x0008, 0x0010
_SEMI_MIXED, _MIXED, _NUMBER, _INTEGER = 0x0001, 0x0020, 0x0140, 0x0080
_DATE_FLAG, _RANGE_FLAG = 0x0004, 0x0100
_DATE_FLAGS = 0x0504  # a field holding only dates (BrtPCDItemDate items follow)


def _uid(kind: str, number: int, name: str) -> bytes:
    """A stable revision id, so the same workbook always writes the same bytes."""
    return uuid.uuid5(uuid.NAMESPACE_URL, f"xlspy:pivot:{kind}:{number}:{name}").bytes


def _header(kind: str, number: int, name: str) -> bytes:
    return build_record(_AC_BEGIN, _AC_HEADER) + build_record(_UID, _uid(kind, number, name)) + build_record(_AC_END)


def _check(stats: _Stats, field: str) -> None:
    if stats.unsupported:
        raise ValueError(f"pivot field {field!r} holds values a pivot table in XLSB cannot store")


def _type_flags(stats: _Stats) -> int:
    """The BrtBeginPCDFAtbl flags for what a field holds."""
    stringlike = bool(stats.text or stats.booleans or stats.nonfinite)
    has_number = bool(stats.count)
    has_date = bool(stats.dates)
    if not (stringlike or has_number or has_date):
        # A field without any value is typed as text, as before.
        flags = _BASE | _NON_DATE | _STRING | _SEMI_MIXED
        return flags | (_BLANK_FLAG if stats.blank else 0)
    flags = _BASE
    if has_number or stringlike:
        flags |= _NON_DATE
    if has_date:
        flags |= _DATE_FLAG
    if stringlike:
        flags |= _STRING | _SEMI_MIXED
    if stats.blank:
        flags |= _BLANK_FLAG | _SEMI_MIXED
    if sum((has_number, has_date, stringlike)) > 1:
        flags |= _MIXED
    if has_number and not has_date:
        flags |= _NUMBER | (_INTEGER if stats.integer else 0)
    if has_number or has_date:
        flags |= _RANGE_FLAG
    return flags


def _date_payload(value: date | datetime) -> bytes:
    """A BrtPCDIDatetime: year and month as u16, then day, hour, minute, second as u8."""
    hour = value.hour if isinstance(value, datetime) else 0
    minute = value.minute if isinstance(value, datetime) else 0
    second = value.second if isinstance(value, datetime) else 0
    return struct.pack("<HHBBBB", value.year, value.month, value.day, hour, minute, second)


def _field_items(stats: _Stats, values: list | None) -> bytes:
    """BrtBeginPCDFAtbl with the field's shared items, which only an axis field has."""
    count = len(values) if values is not None else 0
    payload = struct.pack("<HI", _type_flags(stats), count)
    if stats.dates:
        low_date, high_date = stats.low_date, stats.high_date
        assert low_date is not None and high_date is not None
        payload += struct.pack("<dd", datetime_to_serial(low_date), datetime_to_serial(high_date))
    elif stats.count:
        payload += struct.pack("<dd", stats.low, stats.high)
    items = []
    for value in values or ():
        if value is _BLANK:
            items.append(build_record(_ITEM_MISSING))
        elif isinstance(value, bool):
            items.append(build_record(_ITEM_BOOLEAN, b"\x01" if value else b"\x00"))
        elif isinstance(value, (datetime, date)):
            items.append(build_record(_ITEM_DATE, _date_payload(value)))
        elif _is_number(value):
            number = float(value)
            if number != number or number in (float("inf"), float("-inf")):
                items.append(build_record(_ITEM_ERROR, bytes((_ERR_NUM,))))
            else:
                items.append(build_record(_ITEM_NUMBER, struct.pack("<d", number)))
        else:
            items.append(build_record(_ITEM_STRING, wide_string(str(value))))
    return build_record(_FIELD_ITEMS, payload) + b"".join(items) + build_record(_END_FIELD_ITEMS)


def pivot_cache_bin(render: PivotRender, pivot_cache_id: int = 0) -> bytes:
    """The cache definition: the source table and one field per column."""
    refreshed = _CACHE_FLAGS + struct.pack("<d", _REFRESHED_DATE) + b"\x01"
    parts = [
        _header("cache", render.cache_id, render.plan.name),
        build_record(
            _CACHE_DEF,
            refreshed + struct.pack("<I", render.records) + wide_string(_REFRESHED_BY),
        ),
        build_record(_SOURCE, bytes(8)),
        build_record(_SOURCE_RANGE, b"\x01\x00\x00" + wide_string(render.plan.table.display_name)),
        build_record(_END_SOURCE_RANGE),
        build_record(_END_SOURCE),
        build_record(_FIELDS, struct.pack("<I", len(render.column_names))),
    ]
    for index, name in enumerate(render.column_names):
        values = render.shared_items.get(index)
        if values is not None:
            stats = _Stats()
            for value in values:
                stats.add(value)
        else:
            stats = render.value_stats.get(index) or _Stats()
        _check(stats, name)
        parts.append(build_record(_FIELD, _FIELD_PREFIX + wide_string(name)))
        parts.append(_field_items(stats, values))
        parts.append(build_record(_END_FIELD))
    parts.append(build_record(_END_FIELDS))
    parts.append(_cache_tail(pivot_cache_id))
    parts.append(build_record(_END_CACHE_DEF))
    return b"".join(parts)


def _items_records(indexes: list[int]) -> bytes:
    """A BrtBeginSXVIs block: one BrtBeginSXVI per item and the default subtotal."""
    parts = [build_record(_VIS, struct.pack("<I", len(indexes) + 1))]
    for index in indexes:
        parts.append(build_record(_VI, b"\x00\x00\x00" + struct.pack("<I", index)))
        parts.append(build_record(_END_VI))
    parts.append(build_record(_VI, b"\x01\x00\x00" + struct.pack("<i", -1)))
    parts.append(build_record(_END_VI))
    parts.append(build_record(_END_VIS))
    return b"".join(parts)


def _line(repeat: int, kind: int, indexes: list[int], data: int = 0) -> bytes:
    """One BrtBeginSXLI (a row or column item) with its item indexes."""
    parts = [
        build_record(
            _LI,
            struct.pack("<HHII", repeat, kind, len(indexes), data),
        )
    ]
    if indexes:
        parts.append(build_record(_LI_INDEXES, struct.pack(f"<{len(indexes)}I", *indexes)))
        parts.append(build_record(_END_LI_INDEXES))
    parts.append(build_record(_END_LI))
    return b"".join(parts)


def _row_items(render: PivotRender) -> bytes:
    lines = [_line(0, 0, [position]) for position in range(len(render.row_items))]
    lines.append(_line(0, _DISPLAY_GRAND, [0]))
    return build_record(_ROW_ITEMS, struct.pack("<I", len(lines))) + b"".join(lines) + build_record(_END_ROW_ITEMS)


def _column_fields_and_items(render: PivotRender) -> bytes:
    count = len(render.value_captions)
    col_field = render.col_field
    if col_field is None:
        if count == 1:
            fields = b""
            lines = [_line(0, 0, [])]
        else:
            fields = _field_list([-2])
            lines = [_line(0, 0, [0])] + [_line(0, 0, [index], index) for index in range(1, count)]
    elif count == 1:
        fields = _field_list([col_field])
        lines = [_line(0, 0, [position]) for position in range(len(render.col_items))]
        lines.append(_line(0, _DISPLAY_GRAND, [0]))
    else:
        fields = _field_list([col_field, -2])
        lines = []
        for position in range(len(render.col_items)):
            lines.append(_line(0, 0, [position, 0]))
            lines.extend(_line(1, 0, [index], index) for index in range(1, count))
        lines.append(_line(0, _DISPLAY_GRAND, [0]))
        lines.extend(_line(0, _DISPLAY_GRAND, [0], index) for index in range(1, count))
    return (
        fields
        + build_record(_COL_ITEMS, struct.pack("<I", len(lines)))
        + b"".join(lines)
        + build_record(_END_COL_ITEMS)
    )


def _field_list(fields: list[int]) -> bytes:
    return build_record(_COL_FIELDS, struct.pack(f"<I{len(fields)}i", len(fields), *fields)) + build_record(
        _END_COL_FIELDS
    )


def pivot_location_payload(render: PivotRender) -> bytes:
    """The BrtBeginSXLocation payload for a rendered pivot."""
    first_col, first_row, last_col, last_row = parse_cell_range(render.ref)
    pages = len(render.filter_indices)
    return struct.pack(
        "<9I",
        first_row,
        last_row,
        first_col,
        last_col,
        first_row + render.first_header_row,
        first_row + render.first_data_row,
        first_col + 1,
        pages,
        1 if pages else 0,
    )


def pivot_layout_bin(render: PivotRender, data_field_format_ids: list[int | None]) -> bytes:
    """Everything between BrtBeginSXLocation and BrtBeginSXStyle: the field and item sections.

    A loaded XLSB pivot whose value fields were added or removed gets this
    span (and the location) regenerated from a fresh render, while its view
    header, style and extension records stay untouched.
    """
    pivot = render.pivot
    pages = len(render.filter_indices)
    data_fields = set(render.value_indices)
    parts = [build_record(_VDS, struct.pack("<I", len(render.column_names)))]
    for index in range(len(render.column_names)):
        axis = 0
        if index == render.row_field:
            axis |= _AXIS_ROW
        if index == render.col_field:
            axis |= _AXIS_COL
        if index in render.filter_indices:
            axis |= _AXIS_PAGE
        if index in data_fields:
            axis |= _AXIS_DATA
        parts.append(build_record(_VD, bytes((axis,)) + _VD_TAIL))
        values = render.shared_items.get(index)
        if values is not None:
            display = (
                render.row_display
                if index == render.row_field
                else render.col_display
                if index == render.col_field
                else sorted(values, key=_sort_key)
            )
            positions = {value: position for position, value in enumerate(values)}
            parts.append(_items_records([positions[value] for value in display]))
        parts.append(build_record(_END_VD))
    parts.append(build_record(_END_VDS))
    parts.append(build_record(_ROW_FIELDS, struct.pack("<Ii", 1, render.row_field)))
    parts.append(build_record(_END_ROW_FIELDS))
    parts.append(_row_items(render))
    parts.append(_column_fields_and_items(render))
    if render.filter_indices:
        parts.append(build_record(_PIS, struct.pack("<I", pages)))
        for index in render.filter_indices:
            parts.append(build_record(_PI, struct.pack("<I", index) + _PAGE_ITEM_TAIL))
            parts.append(build_record(_END_PI))
        parts.append(build_record(_END_PIS))
    parts.append(build_record(_DIS, struct.pack("<I", len(render.value_captions))))
    for column, spec, numfmt in zip(render.value_indices, pivot.value_specs, data_field_format_ids):
        payload = (
            struct.pack(
                "<6I",
                column,
                _XLSB_SUBTOTAL_CODES[spec.function],
                0,
                0,
                0,
                numfmt or 0,
            )
            + b"\x01"
            + wide_string(spec.caption)
        )
        parts.append(build_record(_DI, payload))
        parts.append(build_record(_END_DI))
    parts.append(build_record(_END_DIS))
    return b"".join(parts)


def pivot_table_bin(render: PivotRender, data_field_format_ids: list[int | None]) -> bytes:
    """The pivot table definition; ``data_field_format_ids`` are the styles.bin number formats."""
    pivot = render.pivot
    parts = [
        _header("table", render.pivot_id, render.plan.name),
        build_record(
            _VIEW,
            _view_prefix(pivot.autofit_columns)
            + struct.pack("<I", render.cache_id)
            + wide_string(render.plan.name)
            + wide_string(pivot.data_caption),
        ),
        build_record(_LOCATION, pivot_location_payload(render)),
        build_record(_END_LOCATION),
        pivot_layout_bin(render, data_field_format_ids),
        build_record(_STYLE, struct.pack("<H", _STYLE_FLAGS) + wide_string(pivot.style)),
        _VIEW_TAIL,
        build_record(_END_VIEW),
    ]
    return b"".join(parts)


_XLSB_CODE_FUNCTIONS = {code: name for name, code in _XLSB_SUBTOTAL_CODES.items()}


def _wide_at(payload: bytes, offset: int) -> tuple[str, int] | None:
    if offset < 0 or offset + 4 > len(payload):
        return None
    try:
        return read_wide(payload, offset)
    except (ValueError, struct.error, UnicodeDecodeError):
        return None


def _trailing_pair(payload: bytes) -> tuple[int, str, str] | None:
    """The last two wide strings ending exactly at the payload end, and where the first starts."""
    best: tuple[int, str, str] | None = None
    for offset in range(len(payload) - 8):
        first = _wide_at(payload, offset)
        if first is None:
            continue
        second = _wide_at(payload, first[1])
        if second is not None and second[1] == len(payload):
            best = (offset, first[0], second[0])
    return best


def _shared_item_value(record_id: int, payload: bytes) -> Any:
    """One value in a cache field's shared items, or None for a blank/unknown item."""
    if record_id == _ITEM_STRING:
        value = _wide_at(payload, 0)
        return value[0] if value else ""
    if record_id == _ITEM_NUMBER and len(payload) >= 8:
        return struct.unpack_from("<d", payload, 0)[0]
    if record_id == _ITEM_BOOLEAN:
        return bool(payload and payload[0])
    if record_id == _ITEM_ERROR:
        return float("nan")
    if record_id == _ITEM_DATE and len(payload) >= 8:
        year, month, day, hour, minute, second = struct.unpack_from("<HHBBBB", payload, 0)
        try:
            stamp = datetime(year, month, day, hour, minute, second)
        except ValueError:
            return None
        return stamp.date() if stamp.time() == datetime.min.time() else stamp
    return None


def decode_pivot_cache_details(
    data: bytes,
) -> tuple[list[str], str | None, str | None, str | None, dict[int, tuple[Any, ...]], list[str]]:
    """Field names, source, shared items and edit refusal reasons of a cache definition part."""
    names: list[str] = []
    shared: dict[int, list[Any]] = {}
    reasons: list[str] = []
    source_name = source_sheet = source_ref = None
    current_field: int | None = None
    in_field = False
    for record, payload in records(data):
        if record.record_id == _SOURCE_RANGE:
            parsed = _wide_at(payload, 3)
            if parsed is not None and parsed[1] == len(payload):
                source_name = parsed[0]
            else:
                pair = _trailing_pair(payload)
                if pair is not None:
                    source_sheet, source_ref = pair[1], pair[2]
        elif record.record_id == _FIELD:
            in_field = True
            parsed = _wide_at(payload, 20)
            if parsed is not None:
                names.append(parsed[0])
            else:
                pair = _trailing_pair(payload)
                names.append(pair[2] if pair is not None else "")
            if len(payload) >= 2 and payload[1] & _FIELD_LOAD_FORMULA:
                reasons.append(_CALCULATED_CACHE_FIELD)
            current_field = len(names) - 1
        elif record.record_id == _END_FIELD:
            in_field = False
            current_field = None
        elif record.record_id == _FIELD_GROUP and in_field:
            reasons.append(_GROUPED_CACHE_FIELD)
        elif record.record_id == _FIELD_ITEMS:
            if current_field is not None:
                shared[current_field] = []
        elif record.record_id == _END_FIELD_ITEMS:
            current_field = None
        elif current_field is not None and record.record_id in _ITEM_RECORD_IDS:
            shared[current_field].append(_shared_item_value(record.record_id, payload))
    return names, source_name, source_sheet, source_ref, {i: tuple(v) for i, v in shared.items()}, reasons


def decode_pivot_cache(
    data: bytes,
) -> tuple[list[str], str | None, str | None, str | None, dict[int, tuple[Any, ...]]]:
    """Field names, source and shared items of a cache definition part."""
    names, source_name, source_sheet, source_ref, shared, _reasons = decode_pivot_cache_details(data)
    return names, source_name, source_sheet, source_ref, shared


def pivot_cache_source_table(data: bytes) -> str | None:
    """The source table name of a binary cache definition, or None for another source."""
    try:
        _names, source_name, source_sheet, source_ref, _shared = decode_pivot_cache(data)
    except (struct.error, IndexError, KeyError, TypeError, ValueError):
        return None
    if source_name is None or source_sheet is not None or source_ref is not None:
        return None
    return source_name


def rename_pivot_cache_source(data: bytes, new_name: str) -> bytes:
    """Return a cache definition part with its source table renamed, keeping other records."""
    replacement = build_record(_SOURCE_RANGE, b"\x01\x00\x00" + wide_string(new_name))
    return replace_records(data, {_SOURCE_RANGE}, replacement)


def decode_pivot_table(data: bytes) -> dict[str, Any]:
    """The facts of a pivot table part the loaded model exposes."""
    facts: dict[str, Any] = {
        "name": "",
        "cache_id": 0,
        "data_caption": "Values",
        "autofit_columns": False,
        "location": "",
        "vd_axes": [],
        "row_fields": [],
        "col_fields": [],
        "page_fields": [],
        "data_fields": [],
        "style": None,
        "row_items": [],
        "col_items": [],
        "field_items": {},
        "first_header_row": 0,
        "first_data_row": 0,
        "first_data_col": 0,
    }
    section: str | None = None
    pending_li: tuple[int, int, int, int] | None = None
    vd_index = -1
    for record, payload in records(data):
        kind = record.record_id
        if kind == _VIEW:
            pair = _trailing_pair(payload)
            if pair is not None and pair[0] >= 4:
                facts["cache_id"] = struct.unpack_from("<I", payload, pair[0] - 4)[0]
                facts["name"], facts["data_caption"] = pair[1], pair[2]
            facts["autofit_columns"] = bool(
                len(payload) > _AUTOFORMAT_BYTE and payload[_AUTOFORMAT_BYTE] & _AUTOFORMAT_MASK
            )
        elif kind == _LOCATION and len(payload) >= 32:
            first_row, last_row, first_col, last_col = struct.unpack_from("<4I", payload, 0)
            facts["location"] = f"{column_label(first_col)}{first_row + 1}:{column_label(last_col)}{last_row + 1}"
            header_abs, data_abs, data_col_abs = struct.unpack_from("<3I", payload, 16)
            facts["first_header_row"] = header_abs - first_row
            facts["first_data_row"] = data_abs - first_row
            facts["first_data_col"] = data_col_abs - first_col
        elif kind == _VD:
            vd_index += 1
            facts["vd_axes"].append(payload[0] if payload else 0)
        elif kind == _VI and vd_index >= 0 and len(payload) >= 7:
            index = struct.unpack_from("<i", payload, 3)[0]
            if index >= 0:
                facts["field_items"].setdefault(vd_index, []).append((index, payload[1] == 1))
        elif kind == _ROW_ITEMS:
            section = "row"
        elif kind == _END_ROW_ITEMS:
            section = None
        elif kind == _COL_ITEMS:
            section = "col"
        elif kind == _END_COL_ITEMS:
            section = None
        elif kind == _LI and len(payload) >= 12:
            pending_li = struct.unpack_from("<HHII", payload, 0)
            if pending_li[2] == 0 and section is not None:
                # An item with no indexes (a lone data line) has no
                # BrtBeginSXLIIndexes record following it.
                repeat, item_kind, _count, data_index = pending_li
                kind_name = {0: None, 1: "default", _DISPLAY_GRAND: "grand"}.get(item_kind, f"kind{item_kind}")
                facts[f"{section}_items"].append(((), kind_name, data_index, repeat))
                pending_li = None
        elif kind == _LI_INDEXES and pending_li is not None and section is not None:
            repeat, item_kind, count, data_index = pending_li
            xs = tuple(struct.unpack_from("<I", payload, 4 * i)[0] for i in range(min(count, len(payload) // 4)))
            kind_name = {0: None, 1: "default", _DISPLAY_GRAND: "grand"}.get(item_kind, f"kind{item_kind}")
            facts[f"{section}_items"].append((xs, kind_name, data_index, repeat))
            pending_li = None
        elif kind in (_ROW_FIELDS, _COL_FIELDS) and len(payload) >= 4:
            count = struct.unpack_from("<I", payload, 0)[0]
            indexes = [
                struct.unpack_from("<i", payload, 4 + 4 * i)[0] for i in range(min(count, (len(payload) - 4) // 4))
            ]
            facts["row_fields" if kind == _ROW_FIELDS else "col_fields"] = indexes
        elif kind == _PI and len(payload) >= 4:
            facts["page_fields"].append(struct.unpack_from("<I", payload, 0)[0])
        elif kind == _DI and len(payload) >= 25:
            # The three DWORDs after the subtotal code carry the "show values
            # as" calculation (showAs/baseField/baseItem); xlspy writes zeros
            # there and rewrites them as zeros when a pivot is edited, so a
            # nonzero triple marks a calculation the edit path cannot keep.
            column, code, show_as, base_field, base_item, numfmt = struct.unpack_from("<i5I", payload, 0)
            caption = _wide_at(payload, 25)
            function = _XLSB_CODE_FUNCTIONS.get(code, f"code{code}")
            settings = (show_as, base_field, base_item)
            facts["data_fields"].append((column, function, caption[0] if caption else None, numfmt, settings))
        elif kind == _STYLE and len(payload) >= 2:
            try:
                style = read_wide(payload, 2, nullable=True)[0]
            except (ValueError, struct.error, UnicodeDecodeError):
                style = None
            facts["style"] = style
    facts["field_items"] = {index: tuple(items) for index, items in facts["field_items"].items()}
    return facts


def workbook_pivot_caches_bin(cache_ids: list[tuple[int, str]]) -> bytes:
    """The workbook's list of caches: ``(cache id, relationship id)`` per cache."""
    if not cache_ids:
        return b""
    body = b"".join(
        build_record(_CACHE_ID, struct.pack("<I", cache_id) + wide_string(rel_id)) + build_record(_END_CACHE_ID)
        for cache_id, rel_id in cache_ids
    )
    return build_record(_CACHE_IDS) + body + build_record(_END_CACHE_IDS)
