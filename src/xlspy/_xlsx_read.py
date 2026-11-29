"""Incremental XLSX rows and shared-formula expansion."""

from __future__ import annotations

import codecs
import datetime
import re
from collections.abc import Iterator
from typing import Any
from ._rows import rows_in_place
from ._safe_xml import fromstring as safe_fromstring, iterparse as safe_iterparse

from ._errors import CellError
from ._metadata import MAIN, namespace_of
from ._text import xstring_unescape
from . import _accel
from .excel_dates import serial_to_datetime
from .exceptions import InvalidFileError
from .refs import cell_position, column_label, parse_cell_range, shift_references
from .refs import _column_index as _column_index

# Fast path for data_only reads: regular expressions over the raw sheet XML.
# Anything they cannot handle exactly is handed to the ElementTree path, row by row.
_CHUNK = 1 << 18  # Bounds the text buffer: each chunk is decoded and concatenated into it.

# Guardrails shared with the native scanner (rust/xlspy_core/src/xlsx_read.rs).
# They are published in docs/performance.md; keep the two in step.
MAX_SHEET_COLUMNS = 16_384
MAX_SHEET_ROWS = 1_048_576
MAX_PENDING_ROW_BYTES = 64 << 20

# Adaptive fallback. A row the fast path cannot reproduce exactly already goes to
# ElementTree on its own; when that keeps happening, the rest of the sheet does
# too, instead of paying for a regex scan and a tiny ElementTree document per row.
# The limits keep the cost of pathological sheets bounded. The model loader gets a
# longer run: a block of formula rows near the top is common, and the sheet below
# it may still be plain rows the native scanner reads quickly.
FALLBACK_CONSECUTIVE_LIMIT = 32
FALLBACK_MODEL_CONSECUTIVE_LIMIT = 128
FALLBACK_SAMPLE_ROWS = 512
FALLBACK_RATIO = 0.25
_SHEET_DATA_OPEN_B = re.compile(rb"<sheetData\b[^>]*?(/?)>")
_ROOT = re.compile(r"<worksheet\b[^>]*>")
_ROW = re.compile(r"<row\b([^>]*?)(?:/>|>(.*?)</row>)", re.S)
# XML allows whitespace around `=` in an attribute and either quote style.
_ROW_NUM = re.compile(r"""(?:^|\s)r\s*=\s*["'](\d+)["']""")
_R_ATTR = re.compile(r"""(?:^|\s)r\s*=""")
_CELL = re.compile(
    r'<c((?: \w+="[^"]*")*)\s*'
    r"(?:/>|>(?:<f\b[^>]*/>|<f\b[^>]*>[^<]*</f>)?(?:<v>([^<]*)</v>|<is>(.*?)</is>)?</c>)",
    re.S,
)
_ATTR = re.compile(r' (\w+)="([^"]*)"')
_REF = re.compile(r"[A-Z]{1,3}[0-9]+")
_INLINE_T = re.compile(r'<t(?: xml:space="preserve")?>([^<]*)</t>')
_PREFIXED = re.compile(r"</?[A-Za-z_][\w.-]*:")
_XMLNS = re.compile(r"""xmlns\s*=\s*(["'])([^"']+)\1""")
_ENCODING = re.compile(r"""encoding\s*=\s*(["'])([^"']+)\1""")


class _Fallback(Exception):
    """Raised by the fast path for a row it does not handle exactly."""


class _FallbackRows:
    """When the fast scanner should hand the rest of a sheet to ElementTree.

    ``fallback()`` returns True after ``consecutive`` rows in a row need the XML
    parser, or when ``FALLBACK_RATIO`` of at least ``FALLBACK_SAMPLE_ROWS`` rows
    do. The model loader never sees the rows the native scanner builds itself, so
    it passes each fallback row's number, uses
    ``FALLBACK_MODEL_CONSECUTIVE_LIMIT`` instead of the ratio, and treats a gap in
    the numbering as the end of the run.
    """

    __slots__ = ("_rows", "_fallbacks", "_run", "_last_row", "_ratio", "_consecutive")

    def __init__(self, *, ratio: bool = True, consecutive: int = FALLBACK_CONSECUTIVE_LIMIT) -> None:
        self._rows = 0
        self._fallbacks = 0
        self._run = 0
        self._last_row: int | None = None
        self._ratio = ratio
        self._consecutive = consecutive

    def row(self) -> None:
        """A row the fast scanner read itself."""
        self._rows += 1
        self._run = 0

    def fallback(self, row_number: int | None = None) -> bool:
        """A row handed to ElementTree; True when the rest of the sheet should
        go there too. ``row_number`` is the model loader's row hint."""
        self._rows += 1
        self._fallbacks += 1
        if row_number is not None:
            self._run = self._run + 1 if self._last_row is not None and row_number == self._last_row + 1 else 1
            self._last_row = row_number
        elif self._ratio:
            self._run += 1
        else:
            self._run = 1  # the model loader cannot tell whether the run broke
        if self._run >= self._consecutive:
            return True
        return self._ratio and self._rows >= FALLBACK_SAMPLE_ROWS and self._fallbacks >= FALLBACK_RATIO * self._rows


class _ChainedStream:
    """Serve ``head`` first, then the rest of ``stream``.

    Continues a worksheet part after the fast scanner gave up on a row.
    ``track_tail`` records what was read after ``</sheetData>``, for callers that
    rebuild the part with an empty ``<sheetData/>``.
    """

    __slots__ = ("_head", "_stream", "_track_tail", "_scan", "_tail")

    _CLOSE = b"</sheetData>"

    def __init__(self, head: bytes, stream: Any, *, track_tail: bool = False) -> None:
        self._head = head
        self._stream = stream
        self._track_tail = track_tail
        self._scan = b""
        self._tail: bytes | None = None

    def read(self, size: int = -1) -> bytes:
        data: bytes
        if self._head:
            if size is None or size < 0:
                data = self._head + self._stream.read()
                self._head = b""
            else:
                data = self._head[:size]
                self._head = self._head[size:]
        else:
            data = self._stream.read(size)
        if self._track_tail:
            self._remember(data)
        return data

    def _remember(self, data: bytes) -> None:
        if not data:
            return
        if self._tail is not None:
            self._tail += data
            return
        scan = self._scan + data
        at = scan.find(self._CLOSE)
        if at < 0:
            # Keep only enough to see the tag split across reads.
            self._scan = scan[-(len(self._CLOSE) - 1) :]
            return
        self._tail = scan[at + len(self._CLOSE) :]
        self._scan = b""

    def tail(self) -> bytes:
        """Bytes read after ``</sheetData>``; empty unless ``track_tail``."""
        return self._tail or b""


def translate_formula(text: str, origin: str, target: str) -> str:
    """Translate relative A1 references in a shared formula (without evaluating)."""
    c1, r1, _, _ = parse_cell_range(origin)
    c2, r2, _, _ = parse_cell_range(target)
    return shift_references(text, r2 - r1, c2 - c1)


def iter_xlsx_indexed_rows(reader: Any, sheet_name: str, data_only: bool = True) -> Iterator[Any]:
    """Yield ``(row_number, [(column, value), ...])`` with worksheet coordinates
    (1-based rows, 0-based columns). Rows absent from the XML are not yielded."""
    path = reader._sheet_part(sheet_name)
    if path is None:
        return  # a chartsheet: no cells
    if data_only:
        with reader._archive.open(path) as stream:
            probe = _probe_fast(stream)
            if probe is not None:
                rows = _iter_native(reader, stream, probe)
                if rows is not None:
                    yield from rows
                    return
                yield from _iter_fast(reader, stream, probe)
                return
    yield from _iter_etree(reader, path, data_only)


def read_xlsx_rows(reader: Any, sheet_name: str, data_only: bool = True) -> Iterator[Any]:
    """Yield one list per worksheet row: see ``rows_in_place``."""
    return rows_in_place(iter_xlsx_indexed_rows(reader, sheet_name, data_only))


def _iter_etree(reader: Any, path: str, data_only: bool) -> Iterator[Any]:
    with reader._archive.open(path) as stream:
        yield from _iter_etree_rows(reader, stream, data_only, None, 1, None)


def _iter_etree_rows(
    reader: Any,
    stream: Any,
    data_only: bool,
    ns: str | None,
    next_row: int,
    shared: dict[Any, Any] | None,
) -> Iterator[Any]:
    """Yield the rows of a worksheet part read by ElementTree.

    ``ns``, ``next_row`` and ``shared`` carry the state of a fast path that gave
    up mid-sheet; a whole part starts with ``None``, ``1`` and ``None``.
    """
    if shared is None:
        shared = {}
    namespace = MAIN if ns is None else ns
    stack: list[Any] = []
    for event, node in safe_iterparse(stream, events=("start", "end")):
        if event == "start":
            if not stack and ns is None:
                namespace = namespace_of(node.tag) or MAIN  # Transitional or Strict
            stack.append(node)
            continue
        if node.tag == f"{{{namespace}}}row" and len(stack) >= 2 and stack[-2].tag == f"{{{namespace}}}sheetData":
            row_number, cells = _row_from_element(reader, node, namespace, next_row, data_only, shared)
            next_row = row_number + 1
            stack[-2].remove(node)
            node.clear()
            stack.pop()
            yield row_number, cells
            continue
        stack.pop()


def _row_from_element(
    reader: Any,
    node: Any,
    ns: str,
    next_row: int,
    data_only: bool,
    shared: dict[Any, Any] | None,
) -> tuple[int, list[Any]]:
    if shared is None:
        shared = {}
    row_number = int(node.get("r", next_row))
    cells = []
    next_col = 0
    for cell in node:
        if cell.tag != f"{{{ns}}}c":
            continue
        ref = cell.get("r")
        col = cell_position(ref)[0] if ref else next_col
        ref = ref or f"{column_label(col)}{row_number}"
        next_col = col + 1
        formula = cell.find(f"{{{ns}}}f")
        if not data_only and formula is not None:
            if formula.get("t") == "shared":
                index = formula.attrib["si"]
                if formula.text:
                    shared[index] = (ref, formula.text)
                if index not in shared:
                    raise ValueError("shared formula precedes its master")
                origin, text = shared[index]
                value = "=" + translate_formula(text, origin, ref)
            else:
                value = "=" + (formula.text or "")
        else:
            value = _xlsx_cell_value(reader, cell, ns)
        cells.append((col, value))
    return row_number, cells


def _date_style_flags(reader: Any) -> list[bool]:
    """Per cell-style flag: True when the style's number format is a date."""
    formats = reader._number_formats_type_dict
    return [formats.get(xf["numFmtId"]) is datetime.datetime for xf in reader._styles_cell_xfs_array]


class _FastSheet:
    """Per-sheet state of the fast path: workbook tables and a column-letter cache."""

    def __init__(self, reader: Any, ns: str, root_tag: str) -> None:
        self.strings = reader._shared_string_array
        self.date_1904 = reader._date_1904
        self.is_date_style = _date_style_flags(reader)
        self.columns: dict[str, int] = {}
        self.reader = reader
        self.ns = ns
        self.root_tag = root_tag


def _probe_fast(stream: Any, with_head: bool = False) -> tuple[Any, ...] | None:
    """Read up to the sheetData start tag. Return ``(text, decoder, root_tag, ns, raw)``
    when the fast path applies (UTF-8, unprefixed tags, non-empty sheetData), otherwise
    ``None``. ``text`` and ``decoder`` continue the Python reader; ``raw`` is the same
    tail of bytes for the native reader."""
    raw = b""
    match = None
    while True:
        chunk = stream.read(_CHUNK)
        if not raw and chunk[:2] in (codecs.BOM_UTF16_LE, codecs.BOM_UTF16_BE):
            return None
        raw += chunk
        match = _SHEET_DATA_OPEN_B.search(raw)
        if match or not chunk:
            break
    if match is None or match.group(1):
        return None
    head = raw[: match.end()]
    head_text = head.decode("utf-8")
    root = _ROOT.search(head_text)
    if root is None or _PREFIXED.search(head_text):
        return None
    declaration = _ENCODING.search(head_text, 0, root.start())
    if declaration and declaration.group(2).lower() not in ("utf-8", "utf8"):
        return None
    xmlns = _XMLNS.search(root.group(0))
    ns = xmlns.group(2) if xmlns else MAIN
    decoder = codecs.getincrementaldecoder("utf-8")()
    tail = raw[match.end() :]
    result = decoder.decode(tail, False), decoder, root.group(0), ns, tail
    return result + (head,) if with_head else result


def _iter_native(reader: Any, stream: Any, probe: Any) -> Iterator[Any] | None:
    """Rows from the native scanner, or None when the extension does not provide it."""
    _text, _decoder, root_tag, ns, raw = probe
    rows = _accel.read_xlsx_worksheet(
        stream, raw, reader._shared_string_array, _date_style_flags(reader), reader._date_1904
    )
    if rows is None:
        return None
    return _native_rows(reader, stream, rows, root_tag, ns)


def _native_rows(reader: Any, stream: Any, rows: Any, root_tag: str, ns: str) -> Iterator[Any]:
    """Resolve the native scanner's fallback rows with the XML parser, and hand it
    the rest of the sheet once they stop being rare."""
    next_row = 1
    policy = _FallbackRows()
    for item in rows:
        if isinstance(item, bytes):
            root = safe_fromstring((root_tag + item.decode("utf-8") + "</worksheet>").encode("utf-8"))
            row_number, cells = _row_from_element(reader, root[0], ns, next_row, True, None)
            rows.resume(row_number)
            next_row = row_number + 1
            yield row_number, cells
            if policy.fallback():
                prefix = root_tag.encode("utf-8") + b"<sheetData>" + rows.tail()
                yield from _iter_etree_rows(reader, _ChainedStream(prefix, stream), True, ns, next_row, None)
                return
            continue
        policy.row()
        row_number, cells = item
        next_row = row_number + 1
        yield row_number, cells


def _iter_fast(reader: Any, stream: Any, probe: Any) -> Iterator[Any]:
    text, decoder, root_tag, ns, _raw = probe
    sheet = _FastSheet(reader, ns, root_tag)
    policy = _FallbackRows()
    next_row = 1
    while True:
        chunk = stream.read(_CHUNK)
        text += decoder.decode(chunk, not chunk)
        pos = 0
        for match in _ROW.finditer(text):
            pos = match.end()
            fallback = False
            try:
                row_number, cells = _fast_row(sheet, match.group(1), match.group(2), next_row)
            except _Fallback:
                fallback = True
                root = safe_fromstring((root_tag + match.group(0) + "</worksheet>").encode("utf-8"))
                row_number, cells = _row_from_element(reader, root[0], ns, next_row, True, None)
            else:
                policy.row()
            next_row = row_number + 1
            yield row_number, cells
            if fallback and policy.fallback():
                pending = decoder.getstate()[0]
                prefix = (root_tag + "<sheetData>" + text[match.end() :]).encode("utf-8") + pending
                yield from _iter_etree_rows(reader, _ChainedStream(prefix, stream), True, ns, next_row, None)
                return
        done = "</sheetData>" in text[pos:]
        text = text[pos:]
        if not done and len(text) > MAX_PENDING_ROW_BYTES:
            raise InvalidFileError(f"worksheet XML holds more than {MAX_PENDING_ROW_BYTES} bytes without closing a row")
        if done or not chunk:
            return


def _fast_row(sheet: _FastSheet, attrs: str, body: str | None, next_row: int) -> tuple[int, list[Any]]:
    row_match = _ROW_NUM.search(attrs)
    if row_match:
        row_number = int(row_match.group(1))
    elif _R_ATTR.search(attrs):
        raise _Fallback
    else:
        row_number = next_row
    if body is None:
        return row_number, []

    cells = []
    next_col = 0
    matched = 0
    columns = sheet.columns
    for cell in _CELL.finditer(body):
        matched += 1
        attrs_text, v, inline = cell.group(1, 2, 3)
        if (attrs_text and "&" in attrs_text) or (v and ("&" in v or "\r" in v)):
            # Entities and carriage returns in values are decoded by the XML parser only.
            raise _Fallback
        attributes = dict(_ATTR.findall(attrs_text)) if attrs_text else {}
        ref = attributes.get("r")
        if ref:
            # Column letters are the reference without its trailing digits; only unseen letters are validated.
            # References refs.cell_position refuses (no row, row 0 or past the sheet, a column past XFD) go
            # to the XML parser, which raises for them.
            letters = ref.rstrip("0123456789")
            col = columns.get(letters)
            if col is None:
                if _REF.fullmatch(ref) is None:
                    raise _Fallback
                col = _column_index(letters)
                if col >= MAX_SHEET_COLUMNS:
                    raise _Fallback
                columns[letters] = col
            digits = len(ref) - len(letters)
            if not digits or (digits > 6 or ref[len(letters)] == "0") and not 1 <= int(ref[len(letters) :]) <= 1048576:
                raise _Fallback
        else:
            col = next_col
        next_col = col + 1
        if v and "t" not in attributes:
            # Plain number (the common case), inlined; a date style goes through the shared converter.
            style_text = attributes.get("s")
            style = int(style_text) if style_text is not None else 0
            if style < len(sheet.is_date_style) and sheet.is_date_style[style]:
                value = _fast_value(sheet, attributes, v, inline)
            else:
                value = float(v) if ("." in v or "e" in v or "E" in v) else int(v)
        else:
            value = _fast_value(sheet, attributes, v, inline)
        cells.append((col, value))
    # Any <c that the pattern did not match, or a prefixed tag, means this row needs the XML parser.
    if matched != body.count("<c") or _PREFIXED.search(body):
        raise _Fallback
    return row_number, cells


def _fast_value(sheet: _FastSheet, attributes: dict[str, str], v: str | None, inline: str | None) -> Any:
    kind = attributes.get("t", "n")
    if kind == "inlineStr":
        if inline is None:
            return ""
        text_match = _INLINE_T.fullmatch(inline)
        if text_match is None or "&" in inline or "\r" in inline:
            raise _Fallback
        return xstring_unescape(text_match.group(1))
    if kind == "s":
        index = int(v) if v else 0
        return sheet.strings[index] if 0 <= index < len(sheet.strings) else (v or "")
    if kind == "b":
        return (v or "") == "1"
    if kind == "e":
        return CellError("error:" + (v or ""))
    if kind == "str":
        if v and ("&" in v or "\r" in v):
            raise _Fallback
        return xstring_unescape(v or "")
    if kind == "d":
        return datetime.datetime.fromisoformat(v) if v else None
    if not v:
        return None
    style_text = attributes.get("s")
    style = int(style_text) if style_text is not None else 0
    if style < len(sheet.is_date_style) and sheet.is_date_style[style]:
        try:
            return serial_to_datetime(float(v), sheet.date_1904)
        except (ValueError, OverflowError):
            return v
    return float(v) if ("." in v or "e" in v or "E" in v) else int(v)


def _xlsx_cell_value(reader: Any, cell: Any, ns: str = MAIN) -> Any:
    kind = cell.get("t", "n")
    if kind == "inlineStr":
        inline = cell.find(f"{{{ns}}}is")
        return (
            xstring_unescape(
                "".join(
                    n.text or ""
                    for child in inline
                    for n in (
                        [child]
                        if child.tag == f"{{{ns}}}t"
                        else child.findall(f"{{{ns}}}t")
                        if child.tag == f"{{{ns}}}r"
                        else []
                    )
                )
            )
            if inline is not None
            else ""
        )
    value = cell.findtext(f"{{{ns}}}v", "")
    if kind == "s":
        index = int(value) if value else 0
        return reader._shared_string_array[index] if 0 <= index < len(reader._shared_string_array) else value
    if kind == "b":
        return value == "1"
    if kind == "e":
        return CellError("error:" + value)
    if kind == "str":
        return xstring_unescape(value)
    if kind == "d":
        return datetime.datetime.fromisoformat(value) if value else None
    if not value:
        return None
    style = int(cell.get("s", "0"))
    if style < len(reader._styles_cell_xfs_array):
        fmt = reader._styles_cell_xfs_array[style]["numFmtId"]
        if reader._number_formats_type_dict.get(fmt) is datetime.datetime:
            try:
                return serial_to_datetime(float(value), reader._date_1904)
            except (ValueError, OverflowError):
                return value
    return float(value) if any(ch in value for ch in ".eE") else int(value)
