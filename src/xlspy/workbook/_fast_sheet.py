"""Streaming loader for the ``<sheetData>`` of an XLSX worksheet.

Rows are matched with regular expressions, like ``_xlsx_read._iter_fast``, but
keep what the editable model needs: style ids, cell types and formula text.
A row the patterns cannot reproduce exactly goes through ElementTree and the
shared ``_load_row``, so both paths build identical cells. The rest of the
worksheet part (everything outside ``<sheetData>``) is returned for the normal
element-by-element reader.
"""

from __future__ import annotations

import datetime as _datetime
from collections.abc import Callable
from typing import IO, Any, cast
from .._safe_xml import fromstring as safe_fromstring
from .._safe_xml import iterparse as safe_iterparse

from .. import _accel, _xlsx_read
from .._metadata import MAIN
from .._text import xstring_unescape
from ..exceptions import InvalidFileError
from ._model import CELL_SLOTS, Cell
from ._reader import _apply_row_attributes, _date_kind, _load_row, _number_value
from .._xlsx_read import _Fallback as _Fallback
from .._zip_package import ZipPackage
from ._model import Worksheet
from ._styles import XlsxStyleTable

_ROW_ATTRIBUTES = (" ht=", " hidden=", " outlineLevel=", " collapsed=")
_TYPED = frozenset({"s", "inlineStr", "b", "e", "str", "d"})


def read_sheet_data(
    sheet: Worksheet,
    package: ZipPackage,
    sheet_path: str,
    style_table: XlsxStyleTable,
    *,
    data_only: bool,
    date_1904: bool,
    shared_strings: list[str],
    rich_text: bool,
) -> tuple[int, int, bytes] | None:
    """Load the rows into ``sheet``. Return ``(max_row, max_column, remainder)``
    where ``remainder`` is the worksheet XML with an empty ``<sheetData/>``, or
    ``None`` (nothing loaded) when the part needs the element-by-element reader."""
    with package.open_entry(sheet_path) as stream:
        probe = _xlsx_read._probe_fast(stream, with_head=True)
        if probe is None or probe[3] != MAIN:
            return None
        text, decoder, root_tag, _ns, raw, head = probe
        if _accel._native_read_xlsx_worksheet is not None:
            return _load_rows_native(
                sheet,
                stream,
                raw,
                root_tag,
                head,
                style_table,
                data_only,
                date_1904,
                shared_strings,
                rich_text,
            )
        return _load_rows(
            sheet,
            stream,
            text,
            decoder,
            root_tag,
            head,
            style_table,
            data_only,
            date_1904,
            shared_strings,
            rich_text,
        )


_DATE_KINDS = {None: 0, "date": 1, "time": 2, "duration": 3}


def _load_rows_native(
    sheet: Worksheet,
    stream: Any,
    raw: bytes,
    root_tag: str,
    head: bytes,
    style_table: XlsxStyleTable,
    data_only: bool,
    date_1904: bool,
    shared_strings: list[str],
    rich_text: bool,
) -> tuple[int, int, bytes]:
    """The native scanner creates the cells of plain rows; the rows it leaves (formulas,
    row attributes, unusual markup) go through ElementTree as in ``_load_rows``. When
    they stop being rare, the rest of the sheet does too."""
    kinds = [_DATE_KINDS[_date_kind(style.number_format)] for style in style_table.styles]
    rows = _accel._native_read_xlsx_worksheet(
        stream,
        raw,
        shared_strings,
        kinds,
        date_1904,
        (Cell, CELL_SLOTS, sheet, sheet._cells, data_only, rich_text),
    )
    next_row = 1
    max_row = max_column = 0
    shared: dict = {}
    policy = _xlsx_read._FallbackRows(ratio=False, consecutive=_xlsx_read.FALLBACK_MODEL_CONSECUTIVE_LIMIT)
    for item in rows:
        root = safe_fromstring((root_tag + item.decode("utf-8") + "</worksheet>").encode("utf-8"))
        # Rows the native scanner loaded itself are not yielded, so its own count is the
        # one that knows which number a row without r gets.
        expected = rows.next_row()
        row_number, row_max, column_max = _load_row(
            sheet,
            root[0],
            next_row if expected is None else expected,
            style_table,
            data_only=data_only,
            date_1904=date_1904,
            shared=shared,
            shared_strings=shared_strings,
            rich_text=rich_text,
        )
        rows.resume(row_number)
        next_row = row_number + 1
        max_row = max(max_row, row_max)
        max_column = max(max_column, column_max)
        if policy.fallback(row_number):
            prefix = root_tag.encode("utf-8") + b"<sheetData>" + rows.tail()
            max_row, max_column, tail = _load_etree_rows(
                sheet,
                stream,
                prefix,
                next_row,
                style_table,
                data_only=data_only,
                date_1904=date_1904,
                shared_strings=shared_strings,
                rich_text=rich_text,
                shared=shared,
                max_row=max_row,
                max_column=max_column,
            )
            # The scanner loaded the plain rows before the switch itself, so its
            # bounds cover cells the ElementTree pass never sees.
            loaded_rows, loaded_columns = rows.bounds()
            head_prefix = head[: head.rfind(b"<sheetData")]
            return (
                max(max_row, loaded_rows),
                max(max_column, loaded_columns),
                head_prefix + b"<sheetData/>" + tail,
            )
    loaded_rows, loaded_columns = rows.bounds()
    tail = rows.tail()
    end = tail.find(b"</sheetData>")
    tail = tail[end + len(b"</sheetData>") :] if end >= 0 else b""
    tail += stream.read()
    prefix = head[: head.rfind(b"<sheetData")]
    return (
        max(max_row, loaded_rows),
        max(max_column, loaded_columns),
        prefix + b"<sheetData/>" + tail,
    )


def _load_etree_rows(
    sheet: Worksheet,
    stream: Any,
    prefix: bytes,
    next_row: int,
    style_table: XlsxStyleTable,
    *,
    data_only: bool,
    date_1904: bool,
    shared_strings: list[str],
    rich_text: bool,
    shared: dict,
    max_row: int,
    max_column: int,
) -> tuple[int, int, bytes]:
    """Load the rows of a synthetic worksheet part: ``prefix`` then ``stream``.

    ``prefix`` holds the original ``<worksheet>`` and ``<sheetData>`` start tags
    and every row buffered so far, so ElementTree can finish the part after the
    fast scanner gave up. Return the updated bounds and the bytes after
    ``</sheetData>``.
    """
    chained = _xlsx_read._ChainedStream(prefix, stream, track_tail=True)
    stack: list[Any] = []
    ns = MAIN
    for event, node in safe_iterparse(cast("IO[bytes]", chained), events=("start", "end")):
        if event == "start":
            stack.append(node)
            continue
        if node.tag == f"{{{ns}}}row" and len(stack) >= 2 and stack[-2].tag == f"{{{ns}}}sheetData":
            row_number, row_max, column_max = _load_row(
                sheet,
                node,
                next_row,
                style_table,
                data_only=data_only,
                date_1904=date_1904,
                shared=shared,
                shared_strings=shared_strings,
                rich_text=rich_text,
            )
            next_row = row_number + 1
            max_row = max(max_row, row_max)
            max_column = max(max_column, column_max)
            stack[-2].remove(node)
            node.clear()
            stack.pop()
            continue
        stack.pop()
    # ElementTree may stop at the root end; the rest of the part still belongs to
    # the remainder, so read it (track_tail appends it).
    while chained.read(_xlsx_read._CHUNK):
        pass
    return max_row, max_column, chained.tail()


def _typed_value(kind: str, v: str | None, inline: str | None, rich_text: bool) -> tuple[str, Any]:
    """The model data type and value of a cell of type inlineStr, b, e, str or d.
    Raise _Fallback for text only the XML parser decodes (entities, carriage
    returns) and for rich inline text."""
    value: Any
    if kind == "inlineStr":
        data_type = "s"
        if rich_text:
            raise _Fallback
        if inline is None:
            value = None
        else:
            text_match = _xlsx_read._INLINE_T.fullmatch(inline)
            if text_match is None or "&" in inline or "\r" in inline:
                raise _Fallback
            value = xstring_unescape(text_match.group(1))
    elif kind == "b":
        data_type = "b"
        value = (v or "") == "1"
    elif kind == "e":
        data_type = "e"
        if v and "&" in v:
            raise _Fallback
        value = v or ""
    elif kind == "str":
        data_type = "s"
        if v and ("&" in v or "\r" in v):
            raise _Fallback
        value = xstring_unescape(v or "")
    else:  # "d"
        data_type = "d"
        if v and "&" in v:
            raise _Fallback
        raw = v or ""
        try:
            value = _datetime.datetime.fromisoformat(raw) if raw else None
        except ValueError:
            value = raw
    return data_type, value


def _scan_rows(
    stream: Any,
    text: str,
    decoder: Any,
    fast_row: Callable[[str, str | None], None],
    slow_row: Callable[[str], None],
    give_up: Callable[[str, Any, Any], str] | None = None,
) -> str:
    """Feed each <row> of the sheet data to ``fast_row``, or to ``slow_row`` when the
    fast path gives up; return the decoded XML after </sheetData>. With ``give_up``,
    once the rows that need the XML parser stop being rare, it reads the rest."""
    row_pattern = _xlsx_read._ROW
    chunk_size = _xlsx_read._CHUNK
    policy = _xlsx_read._FallbackRows(consecutive=_xlsx_read.FALLBACK_MODEL_CONSECUTIVE_LIMIT)
    tail: str = ""
    while True:
        chunk = stream.read(chunk_size)
        text += decoder.decode(chunk, not chunk)
        pos = 0
        for match in row_pattern.finditer(text):
            pos = match.end()
            try:
                fast_row(match.group(1), match.group(2))
            except _Fallback:
                if give_up is not None and policy.fallback():
                    return give_up(text[match.start() :], decoder, stream)
                slow_row(match.group(0))
            else:
                policy.row()
        end = text.find("</sheetData>", pos)
        if end >= 0:
            tail = text[end + len("</sheetData>") :]
            break
        text = text[pos:]
        if len(text) > _xlsx_read.MAX_PENDING_ROW_BYTES:
            raise InvalidFileError(
                f"worksheet XML holds more than {_xlsx_read.MAX_PENDING_ROW_BYTES} bytes without closing a row"
            )
        if not chunk:
            tail = ""
            break
    rest = stream.read()
    if rest:
        tail += decoder.decode(rest, True)
    return tail


def _row_number(attrs: str, next_row: int) -> int:
    match = _xlsx_read._ROW_NUM.search(attrs)
    if match:
        return int(match.group(1))
    if _xlsx_read._R_ATTR.search(attrs):
        raise _Fallback
    return next_row


def _row_attributes(attrs: str) -> dict[str, str] | None:
    if attrs and any(name in attrs for name in _ROW_ATTRIBUTES):
        found = _xlsx_read._ATTR.findall(attrs)
        if len(found) != attrs.count("="):
            raise _Fallback
        return dict(found)
    return None


def _cell_position(ref: str | None, next_col: int, row_number: int, columns: dict[str, int]) -> tuple[int, int]:
    if not ref:
        return next_col, row_number
    letters = ref.rstrip("0123456789")
    col = columns.get(letters)
    if col is None:
        if _xlsx_read._REF.fullmatch(ref) is None:
            raise _Fallback
        col = _xlsx_read._column_index(letters)
        if col >= _xlsx_read.MAX_SHEET_COLUMNS:
            raise _Fallback
        columns[letters] = col
    digits = ref[len(letters) :]
    if not (digits.isascii() and digits.isdigit()):
        raise _Fallback
    row = int(digits)
    if not 1 <= row <= _xlsx_read.MAX_SHEET_ROWS:
        raise _Fallback
    return col, row


def _cell_value(
    kind: str,
    v: str | None,
    inline: str | None,
    style_id: int,
    *,
    data_1904: bool,
    shared_strings: Any,
    strings_len: int,
    date_kind_of: Callable[[int], str | None],
    rich_text: bool,
) -> tuple[str, Any]:
    if kind not in _TYPED:
        if not v:
            return "n", None
        try:
            number = float(v)
        except ValueError:
            return "n", v
        date_kind = date_kind_of(style_id)
        if date_kind is None:
            return "n", int(number) if number.is_integer() else number
        return "n", _number_value(number, date_kind, data_1904)
    if kind == "s":
        raw = v or ""
        try:
            index = int(raw)
        except ValueError:
            return "s", raw
        return "s", shared_strings[index] if 0 <= index < strings_len else raw
    return _typed_value(kind, v, inline, rich_text)


def _load_rows(
    sheet: Worksheet,
    stream: Any,
    text: str,
    decoder: Any,
    root_tag: str,
    head: bytes,
    style_table: XlsxStyleTable,
    data_only: bool,
    date_1904: bool,
    shared_strings: list[str],
    rich_text: bool,
) -> tuple[int, int, bytes]:
    columns: dict[str, int] = {}
    date_kinds: dict[int, str | None] = {}
    shared: dict = {}
    strings_len = len(shared_strings)
    set_cell = sheet._set_cell_raw
    cell_pattern = _xlsx_read._CELL
    attr_pattern = _xlsx_read._ATTR
    prefixed = _xlsx_read._PREFIXED
    state = {"next_row": 1, "max_row": 0, "max_column": 0}

    def date_kind_of(style_id: int) -> str | None:
        try:
            return date_kinds[style_id]
        except KeyError:
            style = style_table.style_at(style_id)
            kind = _date_kind(style.number_format if style is not None else None)
            date_kinds[style_id] = kind
            return kind

    def fast_row(attrs: str, body: str | None) -> None:
        row_number = _row_number(attrs, state["next_row"])
        row_attrs = _row_attributes(attrs)
        cells = []
        if body is not None:
            if not data_only and "<f" in body:
                raise _Fallback
            matched = 0
            next_col = 0
            for cell in cell_pattern.finditer(body):
                matched += 1
                attrs_text, v, inline = cell.group(1, 2, 3)
                if (attrs_text and "&" in attrs_text) or (v and ("&" in v or "\r" in v)):
                    # Entities and carriage returns in values are decoded by the XML parser only.
                    raise _Fallback
                attributes = dict(attr_pattern.findall(attrs_text)) if attrs_text else {}
                col, row = _cell_position(attributes.get("r"), next_col, row_number, columns)
                next_col = col + 1
                style_text = attributes.get("s")
                style_id = int(style_text) if style_text else 0
                kind = attributes.get("t", "n")
                data_type, value = _cell_value(
                    kind,
                    v,
                    inline,
                    style_id,
                    data_1904=date_1904,
                    shared_strings=shared_strings,
                    strings_len=strings_len,
                    date_kind_of=date_kind_of,
                    rich_text=rich_text,
                )
                cells.append((row, col + 1, value, data_type, style_id))
            if matched != body.count("<c") or prefixed.search(body):
                raise _Fallback
        # Nothing is created before the row is known to be exact.
        if row_attrs is not None:
            _apply_row_attributes(sheet, row_number, row_attrs)
        state["next_row"] = row_number + 1
        max_row = state["max_row"]  # A row without cells has no place in the sheet's size.
        max_column = state["max_column"]
        for row, column, value, data_type, style_id in cells:
            if value is None and style_id == 0:
                continue
            set_cell(row, column, value, style_id=style_id, data_type=data_type)
            if row > max_row:
                max_row = row
            if column > max_column:
                max_column = column
        state["max_row"] = max_row
        state["max_column"] = max_column

    def slow_row(row_text: str) -> None:
        root = safe_fromstring((root_tag + row_text + "</worksheet>").encode("utf-8"))
        row_number, row_max, column_max = _load_row(
            sheet,
            root[0],
            state["next_row"],
            style_table,
            data_only=data_only,
            date_1904=date_1904,
            shared=shared,
            shared_strings=shared_strings,
            rich_text=rich_text,
        )
        state["next_row"] = row_number + 1
        state["max_row"] = max(state["max_row"], row_max)
        state["max_column"] = max(state["max_column"], column_max)

    def give_up(buffered: str, decoder: Any, stream: Any) -> str:
        pending = decoder.getstate()[0]
        prefix = (root_tag + "<sheetData>" + buffered).encode("utf-8") + pending
        max_row, max_column, tail = _load_etree_rows(
            sheet,
            stream,
            prefix,
            state["next_row"],
            style_table,
            data_only=data_only,
            date_1904=date_1904,
            shared_strings=shared_strings,
            rich_text=rich_text,
            shared=shared,
            max_row=state["max_row"],
            max_column=state["max_column"],
        )
        state["max_row"] = max_row
        state["max_column"] = max_column
        return tail.decode("utf-8")

    tail = _scan_rows(stream, text, decoder, fast_row, slow_row, give_up)
    prefix = head[: head.rfind(b"<sheetData")]
    remainder = prefix + b"<sheetData/>" + tail.encode("utf-8")
    return state["max_row"], state["max_column"], remainder
