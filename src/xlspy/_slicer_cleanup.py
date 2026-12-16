"""Remove slicers and timelines (and their caches) from a package.

Used when a pivot table or a worksheet goes away: the slicer and timeline
parts that pointed at them, their workbook-level caches (unless another
slicer still uses one), the relationships and workbook entries naming those
parts, their defined names and their drawing anchors are dropped together,
the way Excel drops them with the pivot. Discovery is by resolved
relationship target, never by part number or relationship id, because a
loaded file's numbering is its own.

The package is reached through a small adapter: the staged ``_Package`` of
the object model, a live ``ZipPackage``, or the ``updates``/``removed``
dicts an updater is about to apply all present the same surface.
"""

from __future__ import annotations

import html
import re
import struct
from collections.abc import Collection, Iterable
from dataclasses import dataclass, field
from typing import Any, cast
from xml.etree import ElementTree as ET

from ._metadata import CT, PKG_REL
from ._metadata import element_bytes as _bytes
from ._metadata import local_name as _local
from ._safe_xml import fromstring as safe_fromstring
from ._xlsb_metadata import read_wide, records, wide_string
from ._xlsb_slicers import workbook_slicer_caches_bin, workbook_timelines_bin
from ._xlsb_formulas import FormulaContext
from .biff_utils import build_record
from .comments import rels_path as _rels_path
from .comments import resolve_part as _resolve_part_target

_FRT_BEGIN, _FRT_END = 0x23, 0x24
_BEGIN_SLICER, _END_SLICER = 0x43B, 0x43C
_CACHE_DEF_NAME, _CACHE_PIVOT_TABLES, _PCD_BEGIN = 0x435, 0x43D, 0x44C
_BOOK_SLICER_CACHES, _BOOK_SLICER_CACHE = 0x81B, 0x81C
_BOOK_TIMELINES, _BOOK_TIMELINE = 0x823, 0x825
_SHEET_SLICER_LIST, _SHEET_TIMELINES = 0x437, 0x827
_PIVOT_CACHE_SLICER_ID = 0x42A

_TAG_ATTR_RE = re.compile(r"\s([\w.-]+(?::[\w.-]+)?)\s*=\s*\"([^\"]*)\"|\s([\w.-]+(?::[\w.-]+)?)\s*=\s*'([^']*)'")


def _xml_attr_value(tag: str, name: str) -> str | None:
    for match in _TAG_ATTR_RE.finditer(tag):
        key = match.group(1) or match.group(3)
        if key is not None and key.rsplit(":", 1)[-1] == name:
            return html.unescape(match.group(2) if match.group(2) is not None else match.group(4))
    return None


def _element_span(text: str, tag: str, predicate: Any) -> list[tuple[int, int]]:
    """Spans of ``tag`` elements (self-closing or paired) passing ``predicate(tag_text)``."""
    pattern = re.compile(rf"<([\w.-]+:)?{tag}\b[^>]*?(?:/>|>.*?</(?:[\w.-]+:)?{tag}\s*>)", re.S)
    return [(m.start(), m.end()) for m in pattern.finditer(text) if predicate(m.group(0))]


def _remove_spans(text: str, spans: list[tuple[int, int]]) -> str:
    for start, end in reversed(spans):
        text = text[:start] + text[end:]
    return text


def _remove_empty_containers(text: str, tags: Iterable[str]) -> str:
    """Drop paired elements of ``tags`` that hold nothing but whitespace."""
    for tag in tags:
        pattern = re.compile(rf"<([\w.-]+:)?{tag}\b[^>]*>\s*</(?:[\w.-]+:)?{tag}\s*>", re.S)
        text = pattern.sub("", text)
    return text


class _Adapter:
    """One surface over a staged, live or dict-staged package."""

    def __init__(
        self,
        package: Any,
        updates: dict[str, bytes] | None = None,
        removed: list[str] | None = None,
        sheet_names: Iterable[str] = (),
    ) -> None:
        self._package = package
        self._updates = updates
        self._removed = removed
        self._sheet_names = list(sheet_names)
        self._staged = isinstance(getattr(package, "names", None), set)
        self._types_root: ET.Element | None = None
        self.dropped: list[str] = []

    # -- primitive access -------------------------------------------------
    def names(self) -> list[str]:
        if self._updates is not None:
            present = [name for name in self._package.names() if name not in set(self._removed or ())]
            present += [name for name in self._updates if name not in self._package.names()]
            return present
        if self._staged:
            return list(self._package.names)
        return list(self._package.names())

    def has(self, path: str) -> bool:
        return path in self.names()

    def get(self, path: str) -> bytes | None:
        if self._updates is not None:
            if path in self._updates:
                return self._updates[path]
            if path in (self._removed or ()):
                return None
            return self._package.get(path) if self._package.has(path) else None
        if self._staged:
            return cast(bytes | None, self._package.get(path))
        return cast(bytes | None, self._package.get(path)) if self._package.has(path) else None

    def set(self, path: str, data: bytes) -> None:
        if self._updates is not None:
            self._updates[path] = data
            if self._removed is not None and path in self._removed:
                self._removed.remove(path)
            return
        self._package.set(path, data)

    def _raw_remove(self, path: str) -> None:
        if self._updates is not None:
            self._updates.pop(path, None)
            if self._removed is not None and self._package.has(path) and path not in self._removed:
                self._removed.append(path)
            return
        self._package.remove(path)

    # -- content types ------------------------------------------------------
    def _types(self) -> ET.Element:
        if self._staged:
            return cast(ET.Element, self._package.types)
        if self._types_root is None:
            data = self.get("[Content_Types].xml")
            self._types_root = safe_fromstring(data) if data else ET.Element(f"{{{CT}}}Types")
        return self._types_root

    def _store_types(self) -> None:
        if not self._staged:
            ET.register_namespace("", CT)
            self.set("[Content_Types].xml", _bytes(self._types()))

    def flush_types(self) -> None:
        if self._types_root is not None:
            self._store_types()

    def drop_part(self, path: str) -> None:
        """Drop a part, its own relationships part and its content-type override."""
        self._raw_remove(path)
        if self.get(_rels_path(path)) is not None or path in self.dropped:
            self._raw_remove(_rels_path(path))
        types = self._types()
        for node in list(types):
            if node.tag == f"{{{CT}}}Override" and node.get("PartName") == "/" + path:
                types.remove(node)
        self._store_types()
        if path not in self.dropped:
            self.dropped.append(path)

    # -- relationships --------------------------------------------------------
    def rels(self, part: str) -> ET.Element:
        data = self.get(_rels_path(part))
        return safe_fromstring(data) if data else ET.Element(f"{{{PKG_REL}}}Relationships")

    def set_rels(self, part: str, root: ET.Element) -> None:
        ET.register_namespace("", PKG_REL)
        self.set(_rels_path(part), _bytes(root))

    def relationships(self, part: str) -> list[tuple[str, str, str]]:
        """``(resolved target, type, r:id)`` rows of ``part``'s relationships."""
        result = []
        for node in self.rels(part):
            target = node.get("Target")
            if not target or node.get("TargetMode") == "External":
                continue
            result.append((_resolve_part_target(part, target), node.get("Type", ""), node.get("Id", "")))
        return result

    def drop_rel_to(self, source: str, target: str) -> None:
        root = self.rels(source)
        changed = False
        for node in list(root):
            node_target = node.get("Target")
            if (
                node_target
                and node.get("TargetMode") != "External"
                and _resolve_part_target(source, node_target) == target
            ):
                root.remove(node)
                changed = True
        if changed:
            self.set_rels(source, root)

    # -- workbook ---------------------------------------------------------------
    def workbook_part(self) -> str:
        return "xl/workbook.xml" if self.has("xl/workbook.xml") else "xl/workbook.bin"

    def remove_defined_names(self, names: list[str]) -> None:
        """Drop workbook-global defined names (the ``Slicer_…`` links) by name."""
        if not names:
            return
        wanted = {name.casefold() for name in names}
        workbook = self.workbook_part()
        data = self.get(workbook)
        if data is None:
            return
        if workbook.endswith(".xml"):
            text = data.decode("utf-8")
            spans = _element_span(
                text,
                "definedName",
                lambda tag: (
                    (_xml_attr_value(tag, "name") or "").casefold() in wanted
                    and _xml_attr_value(tag, "localSheetId") is None
                ),
            )
            if spans:
                self.set(workbook, _remove_spans(text, spans).encode("utf-8"))
        else:
            context = FormulaContext(self._sheet_names, data)
            changed = False
            for name in names:
                changed = context.remove_name(name, None) or changed
            if changed:
                self.set(workbook, context.write_workbook(data))


def staged_adapter(package: Any, sheet_names: Iterable[str] = ()) -> _Adapter:
    """Adapter over a staged ``_Package`` or any live ``ZipPackage``-like package."""
    return _Adapter(package, sheet_names=sheet_names)


def dict_adapter(
    package: Any, updates: dict[str, bytes], removed: list[str], sheet_names: Iterable[str] = ()
) -> _Adapter:
    """Adapter over an updater's pending ``updates``/``removed`` staging."""
    return _Adapter(package, updates, removed, sheet_names)


@dataclass
class _Cache:
    part: str
    kind: str  # "slicer" or "timeline"
    name: str
    pivots: tuple[str, ...] = ()
    pivot_cache_id: int | None = None


@dataclass
class _Object:
    kind: str
    name: str
    cache_name: str
    part: str
    sheet_part: str
    cache: _Cache | None = None
    extra_pivots: tuple = field(default=())


@dataclass
class PruneResult:
    """What a prune removed: parts dropped, and the cache names that went with them."""

    removed_parts: list[str] = field(default_factory=list)
    cache_names: list[str] = field(default_factory=list)


# -- discovery -----------------------------------------------------------------


def _xml_cache_info(part: str, data: bytes, kind: str) -> _Cache | None:
    try:
        root = safe_fromstring(data)
    except ET.ParseError:
        return None
    if _local(root.tag) not in ("slicerCacheDefinition", "timelineCacheDefinition"):
        return None
    pivots: list[str] = []
    for node in root.iter():
        if _local(node.tag) == "pivotTable" and node.get("name"):
            pivots.append(node.get("name") or "")
    pivot_cache_id = None
    for node in root.iter():
        raw = node.get("pivotCacheId")
        if raw:
            try:
                pivot_cache_id = int(raw)
            except ValueError:
                pass
            break
    return _Cache(
        part=part, kind=kind, name=root.get("name") or "", pivots=tuple(pivots), pivot_cache_id=pivot_cache_id
    )


def _xlsb_cache_info(part: str, data: bytes) -> _Cache | None:
    name = ""
    pivots: list[str] = []
    pivot_cache_id = None
    for record, payload in records(data):
        if record.record_id == _CACHE_DEF_NAME:
            try:
                name, _end = read_wide(payload, 0)
            except (ValueError, struct.error, UnicodeDecodeError):
                pass
        elif record.record_id == _CACHE_PIVOT_TABLES and len(payload) >= 4:
            count = struct.unpack_from("<I", payload, 0)[0]
            offset = 4
            for _ in range(count):
                if offset + 4 > len(payload):
                    break
                offset += 4
                try:
                    pivot_name, offset = read_wide(payload, offset)
                except (ValueError, struct.error, UnicodeDecodeError):
                    break
                if pivot_name:
                    pivots.append(pivot_name)
        elif record.record_id == _PCD_BEGIN and len(payload) >= 8:
            pivot_cache_id = struct.unpack_from("<I", payload, 4)[0]
    if not name and not pivots and pivot_cache_id is None:
        return None
    return _Cache(part=part, kind="slicer", name=name or "", pivots=tuple(pivots), pivot_cache_id=pivot_cache_id)


def _discover_caches(adapter: _Adapter) -> dict[str, _Cache]:
    caches: dict[str, _Cache] = {}
    workbook = adapter.workbook_part()
    for target, kind, _rid in adapter.relationships(workbook):
        tail = kind.rsplit("/", 1)[-1]
        if tail not in ("slicerCache", "timelineCache"):
            continue
        data = adapter.get(target)
        if data is None:
            continue
        info = (
            _xlsb_cache_info(target, data)
            if target.endswith(".bin")
            else _xml_cache_info(target, data, tail.removesuffix("Cache").lower())
        )
        if info is not None and info.name:
            caches[info.name.casefold()] = info
    return caches


def _xml_objects(part: str, data: bytes, kind: str) -> list[tuple[str, str]]:
    try:
        root = safe_fromstring(data)
    except ET.ParseError:
        return []
    tag = "slicer" if kind == "slicer" else "timeline"
    return [
        (node.get("name") or "", node.get("cache") or "")
        for node in root.iter()
        if _local(node.tag) == tag and node.get("cache") is not None
    ]


def _bin_slicer_entries(data: bytes) -> list[tuple[str, str]]:
    found = []
    for record, payload in records(data):
        if record.record_id != _BEGIN_SLICER or len(payload) < 17:
            continue
        try:
            name, offset = read_wide(payload, 17)
            cache, _end = read_wide(payload, offset)
        except (ValueError, struct.error, UnicodeDecodeError):
            continue
        found.append((name or "", cache or ""))
    return found


def _discover_objects(adapter: _Adapter, caches: dict[str, _Cache]) -> list[_Object]:
    objects: list[_Object] = []
    for rels_part in [name for name in adapter.names() if name.endswith(".rels")]:
        source = rels_part.replace("_rels/", "")[: -len(".rels")]
        if source == "_rels/.rels" or not source:
            continue
        for target, kind, _rid in adapter.relationships(source):
            tail = kind.rsplit("/", 1)[-1]
            if tail not in ("slicer", "timeline"):
                continue
            data = adapter.get(target)
            if data is None:
                continue
            entries = _bin_slicer_entries(data) if target.endswith(".bin") else _xml_objects(target, data, tail)
            for name, cache_name in entries:
                objects.append(
                    _Object(
                        kind=tail,
                        name=name,
                        cache_name=cache_name,
                        part=target,
                        sheet_part=source,
                        cache=caches.get(cache_name.casefold()),
                    )
                )
    return objects


# -- part editing ----------------------------------------------------------------


def _remove_xml_entries(adapter: _Adapter, part: str, tag: str, names: set[str]) -> bool:
    """Remove ``tag`` elements whose name matches; True when the part is now empty."""
    data = adapter.get(part)
    if data is None:
        return True
    text = data.decode("utf-8")
    spans = _element_span(text, tag, lambda el: (_xml_attr_value(el, "name") or "").casefold() in names)
    if not spans:
        return False
    text = _remove_spans(text, spans)
    remaining = _element_span(text, tag, lambda el: True)
    if remaining:
        adapter.set(part, text.encode("utf-8"))
        return False
    return True


def _remove_bin_entries(adapter: _Adapter, part: str, names: set[str]) -> bool:
    """Remove BrtBeginSlicer blocks by name; True when no block remains."""
    data = adapter.get(part)
    if data is None:
        return True
    found = list(records(data))
    spans: list[tuple[int, int]] = []
    remaining = 0
    index = 0
    while index < len(found):
        record, payload = found[index]
        if record.record_id == _BEGIN_SLICER:
            end = next((j for j in range(index + 1, len(found)) if found[j][0].record_id == _END_SLICER), None)
            if end is None:
                break
            try:
                name, _offset = read_wide(payload, 17)
            except (ValueError, struct.error, UnicodeDecodeError):
                name = ""
            if (name or "").casefold() in names:
                spans.append((record.header_start, found[end][0].data_end))
            else:
                remaining += 1
            index = end + 1
            continue
        index += 1
    if not spans:
        return False
    if remaining:
        adapter.set(part, _splice(data, spans))
        return False
    return True


def _splice(data: bytes, spans: list[tuple[int, int]]) -> bytes:
    for start, end in reversed(spans):
        data = data[:start] + data[end:]
    return data


def _remove_sheet_object_ref(adapter: _Adapter, sheet_part: str, kind: str, rid: str) -> None:
    """Drop the worksheet ``extLst`` entry naming a removed slicer/timeline part (XLSX).

    The worksheet lists its slicer and timeline parts twice: in its
    relationships and in ``<x14:slicerList>``/``<x15:timelineRefs>`` extLst
    entries by relationship id. Both references have to go.
    """
    if not rid or not sheet_part.endswith(".xml"):
        return
    data = adapter.get(sheet_part)
    if data is None:
        return
    text = data.decode("utf-8")
    tag = "slicer" if kind == "slicer" else "timelineRef"
    spans = _element_span(text, tag, lambda el: (_xml_attr_value(el, "id") or "") == rid)
    if not spans:
        return
    text = _remove_spans(text, spans)
    text = _remove_empty_containers(text, ("slicerList", "timelineRefs", "ext", "extLst"))
    adapter.set(sheet_part, text.encode("utf-8"))


def _frt_block(data: bytes, contains_id: int) -> tuple[int, int, list] | None:
    found = list(records(data))
    for index, (record, _payload) in enumerate(found):
        if record.record_id != _FRT_BEGIN:
            continue
        end = next((j for j in range(index + 1, len(found)) if found[j][0].record_id == _FRT_END), None)
        if end is None:
            return None
        if any(found[k][0].record_id == contains_id for k in range(index, end + 1)):
            return found[index][0].header_start, found[end][0].data_end, found[index : end + 1]
    return None


def _remove_frt_block(adapter: _Adapter, part: str, contains_id: int) -> None:
    data = adapter.get(part)
    if data is None:
        return
    block = _frt_block(data, contains_id)
    if block is not None:
        start, end, _records = block
        adapter.set(part, data[:start] + data[end:])


def _rel_id_of(payload: bytes) -> str:
    if len(payload) < 6:
        return ""
    count = struct.unpack_from("<H", payload, 4)[0]
    try:
        return payload[6 : 6 + 2 * count].decode("utf-16le")
    except UnicodeDecodeError:
        return ""


def _rewrite_book_caches(adapter: _Adapter, workbook: str, kind: str, dropped_rids: set[str]) -> None:
    """Rebuild a workbook's slicer/timeline cache FRT list without the dropped caches."""
    if workbook.endswith(".xml") or not dropped_rids:
        return
    data = adapter.get(workbook)
    if data is None:
        return
    begin_id, entry_id = (
        (_BOOK_SLICER_CACHES, _BOOK_SLICER_CACHE) if kind == "slicer" else (_BOOK_TIMELINES, _BOOK_TIMELINE)
    )
    block = _frt_block(data, begin_id)
    if block is None:
        return
    start, end, block_records = block
    surviving = []
    for record, payload in block_records:
        if record.record_id == entry_id:
            rid = _rel_id_of(payload)
            if rid and rid not in dropped_rids:
                surviving.append(rid)
    rebuilt = workbook_slicer_caches_bin(surviving) if kind == "slicer" else workbook_timelines_bin(surviving)
    adapter.set(workbook, data[:start] + rebuilt + data[end:])


def _remove_workbook_ext_entries(adapter: _Adapter, workbook: str, rids: set[str]) -> None:
    """XLSX: drop ``slicerCache``/``timelineCacheRef`` extLst entries by relationship id."""
    if workbook.endswith(".bin") or not rids:
        return
    data = adapter.get(workbook)
    if data is None:
        return
    text = data.decode("utf-8")
    changed = False
    for tag in ("slicerCache", "timelineCacheRef"):
        spans = _element_span(text, tag, lambda el: (_xml_attr_value(el, "id") or "") in rids)
        if spans:
            text = _remove_spans(text, spans)
            changed = True
    if changed:
        text = _remove_empty_containers(text, ("slicerCaches", "timelineCacheRefs", "ext", "extLst"))
        adapter.set(workbook, text.encode("utf-8"))


def _prune_cache_pivots_xml(adapter: _Adapter, cache: _Cache, removed_pivots: set[str]) -> None:
    data = adapter.get(cache.part)
    if data is None:
        return
    text = data.decode("utf-8")
    spans = _element_span(
        text, "pivotTable", lambda el: (_xml_attr_value(el, "name") or "").casefold() in removed_pivots
    )
    if spans:
        adapter.set(cache.part, _remove_spans(text, spans).encode("utf-8"))


def _prune_cache_pivots_bin(adapter: _Adapter, cache: _Cache, removed_pivots: set[str]) -> None:
    data = adapter.get(cache.part)
    if data is None:
        return
    for record, payload in records(data):
        if record.record_id != _CACHE_PIVOT_TABLES or len(payload) < 4:
            continue
        count = struct.unpack_from("<I", payload, 0)[0]
        offset = 4
        entries: list[tuple[int, str]] = []
        for _ in range(count):
            if offset + 4 > len(payload):
                break
            tab_id = struct.unpack_from("<I", payload, offset)[0]
            try:
                name, offset = read_wide(payload, offset + 4)
            except (ValueError, struct.error, UnicodeDecodeError):
                break
            entries.append((tab_id, name or ""))
        kept = [(tab, name) for tab, name in entries if name.casefold() not in removed_pivots]
        if len(kept) == len(entries):
            return
        rebuilt = struct.pack("<I", len(kept)) + b"".join(
            struct.pack("<I", tab) + wide_string(name) for tab, name in kept
        )
        adapter.set(
            cache.part,
            data[: record.header_start] + build_record(_CACHE_PIVOT_TABLES, rebuilt) + data[record.data_end :],
        )
        return


def _clear_pivot_cache_ext(adapter: _Adapter, pivot_cache_ids: set[int]) -> None:
    """Unlink surviving pivot caches from slicer caches that are gone."""
    if not pivot_cache_ids:
        return
    for part in adapter.names():
        if not (part.startswith("xl/pivotCache/") and part.endswith((".xml", ".bin"))):
            continue
        data = adapter.get(part)
        if data is None:
            continue
        if part.endswith(".xml"):
            text = data.decode("utf-8")
            changed = False
            for cache_id in pivot_cache_ids:
                spans = _element_span(text, "ext", lambda el, cid=cache_id: f'pivotCacheId="{cid}"' in el)
                # _element_span expands to the closing tag; the ext holding the
                # pivotCacheDefinition is the one named by the extension uri.
                spans = [(s, e) for s, e in spans if "pivotCacheDefinition" in text[s:e]]
                if spans:
                    text = _remove_spans(text, spans)
                    changed = True
            if changed:
                text = _remove_empty_containers(text, ("extLst",))
                adapter.set(part, text.encode("utf-8"))
        else:
            for record, payload in records(data):
                if record.record_id == _PIVOT_CACHE_SLICER_ID and len(payload) >= 9:
                    current = struct.unpack_from("<I", payload, 5)[0]
                    if current in pivot_cache_ids:
                        rebuilt = payload[:5] + struct.pack("<I", 0) + payload[9:]
                        adapter.set(
                            part,
                            data[: record.header_start]
                            + build_record(_PIVOT_CACHE_SLICER_ID, rebuilt)
                            + data[record.data_end :],
                        )
                        break


_DRAWING_ANCHOR_TAGS = frozenset(("twoCellAnchor", "oneCellAnchor", "absoluteAnchor"))
_DRAWING_TAG_RE = re.compile(r"<(/?)([\w.-]+:)?([\w.-]+)\b[^>]*?(/?)>|<!--.*?-->|<\?.*?\?>|<!\[CDATA\[.*?\]\]>", re.S)


def _drawing_anchor_spans(xml: str) -> list[tuple[int, int]]:
    """``(start, end)`` of each anchor element directly under a drawing's root."""
    spans = []
    depth = 0
    start = None
    for match in _DRAWING_TAG_RE.finditer(xml):
        if match[3] is None:  # comment, declaration or CDATA
            continue
        closing, local, empty = match[1], match[3], match[4]
        if closing:
            depth -= 1
            if depth == 1 and start is not None:
                spans.append((start, match.end()))
                start = None
            continue
        if depth == 1 and local in _DRAWING_ANCHOR_TAGS:
            if empty:
                spans.append((match.start(), match.end()))
                continue
            start = match.start()
        if not empty:
            depth += 1
    return spans


def _remove_drawing_anchors(adapter: _Adapter, sheet_part: str, names: set[tuple[str, str]]) -> None:
    """Remove the slicer/timeline frames named in ``names`` from the sheet's drawing.

    ``names`` holds ``(kind, name)`` pairs; the frame is an ``sle:slicer`` or
    ``tsle:timeslicer`` element inside a top-level anchor.
    """
    drawing, drawing_rid = next(
        (
            (target, rid)
            for target, kind, rid in adapter.relationships(sheet_part)
            if kind.rsplit("/", 1)[-1] == "drawing"
        ),
        (None, ""),
    )
    if drawing is None:
        return
    data = adapter.get(drawing)
    if data is None:
        return
    text = data.decode("utf-8")
    wanted = {name.casefold() for _kind, name in names}
    spans = []
    for start, end in _drawing_anchor_spans(text):
        frame = text[start:end]
        tag = "sle:slicer" if re.search(r"<(?:[\w.-]+:)?slicer\b", frame) else "tsle:timeslicer"
        match = re.search(rf"<(?:[\w.-]+:)?{re.escape(tag.rsplit(':', 1)[-1])}\b[^>]*>", frame)
        if match and (_xml_attr_value(match.group(0), "name") or "").casefold() in wanted:
            spans.append((start, end))
    if not spans:
        return
    text = _remove_spans(text, spans)
    if _drawing_anchor_spans(text):
        adapter.set(drawing, text.encode("utf-8"))
    else:
        adapter.drop_part(drawing)
        adapter.drop_rel_to(sheet_part, drawing)
        # The worksheet still names the drawing (``<drawing r:id>`` in XML,
        # a BrtDrawing record in binary); take that reference out too, or
        # Excel refuses the file over a relationship that is no longer there.
        sheet_data = adapter.get(sheet_part)
        if sheet_data is not None and drawing_rid:
            if sheet_part.endswith(".xml"):
                sheet_text = sheet_data.decode("utf-8")
                refs = _element_span(sheet_text, "drawing", lambda el: (_xml_attr_value(el, "id") or "") == drawing_rid)
                if refs:
                    adapter.set(sheet_part, _remove_spans(sheet_text, refs).encode("utf-8"))
            elif sheet_part.endswith(".bin"):
                spans_to_drop = []
                for record, payload in records(sheet_data):
                    if record.record_id != 0x226:
                        continue
                    try:
                        rid, _end = read_wide(payload, 0)
                    except (ValueError, struct.error, UnicodeDecodeError):
                        continue
                    if rid == drawing_rid:
                        spans_to_drop.append((record.header_start, record.data_end))
                if spans_to_drop:
                    adapter.set(sheet_part, _splice(sheet_data, spans_to_drop))


# -- the prune itself ----------------------------------------------------------------


def _plan_removals(
    objects: list[_Object],
    removed_pivots: set[str],
    removed_sheets: set[str],
    explicit: Collection[tuple[str, str]] = frozenset(),
) -> tuple[list[_Object], dict[str, tuple[_Cache, set[str]]]]:
    """Which objects go, and which surviving caches lose a pivot entry."""
    to_remove: list[_Object] = []
    pruned_caches: dict[str, tuple[_Cache, set[str]]] = {}
    for obj in objects:
        if obj.sheet_part in removed_sheets or (obj.kind, obj.name.casefold()) in explicit:
            to_remove.append(obj)
            continue
        if not removed_pivots or obj.cache is None:
            continue
        driven = {name.casefold() for name in obj.cache.pivots}
        if not driven & removed_pivots:
            continue
        if driven <= removed_pivots:
            to_remove.append(obj)
        else:
            pruned_caches[obj.cache.part] = (obj.cache, driven & removed_pivots)
    return to_remove, pruned_caches


def _drop_objects(adapter: _Adapter, to_remove: list[_Object]) -> list[str]:
    """Take the objects' anchors and part entries out; return the parts that emptied."""
    by_sheet: dict[str, set[tuple[str, str]]] = {}
    for obj in to_remove:
        by_sheet.setdefault(obj.sheet_part, set()).add((obj.kind, obj.name))
    for sheet_part, sheet_names in by_sheet.items():
        _remove_drawing_anchors(adapter, sheet_part, sheet_names)

    by_part: dict[tuple[str, str], set[str]] = {}
    for obj in to_remove:
        by_part.setdefault((obj.part, obj.kind), set()).add(obj.name.casefold())
    dropped_parts: list[str] = []
    for (part, kind), part_names in by_part.items():
        empty = (
            _remove_bin_entries(adapter, part, part_names)
            if part.endswith(".bin") and kind == "slicer"
            else _remove_xml_entries(adapter, part, kind, part_names)
        )
        if not empty:
            continue
        dropped_parts.append(part)
        adapter.drop_part(part)
        source = next(o for o in to_remove if o.part == part)
        rid = next((r for target, _kind, r in adapter.relationships(source.sheet_part) if target == part), "")
        _remove_sheet_object_ref(adapter, source.sheet_part, source.kind, rid)
        adapter.drop_rel_to(source.sheet_part, part)
        if source.sheet_part.endswith(".bin"):
            _remove_frt_block(
                adapter, source.sheet_part, _SHEET_SLICER_LIST if source.kind == "slicer" else _SHEET_TIMELINES
            )
    return dropped_parts


def _drop_unused_caches(
    adapter: _Adapter, workbook: str, workbook_rids: dict[str, str], to_remove: list[_Object], dropped_parts: list[str]
) -> list[str]:
    """Drop caches no remaining object uses, with their workbook entries."""
    remaining = _discover_objects(adapter, _discover_caches(adapter))
    in_use = {obj.cache_name.casefold() for obj in remaining}
    candidates = {obj.cache.part: obj.cache for obj in to_remove if obj.cache is not None}
    dropped_cache_names: list[str] = []
    dropped_rids: dict[str, set[str]] = {"slicer": set(), "timeline": set()}
    dropped_pivot_cache_ids: set[int] = set()
    for cache_part, cache in candidates.items():
        if cache.name.casefold() in in_use or not adapter.has(cache_part):
            continue
        rid = workbook_rids.get(cache_part, "")
        if rid:
            dropped_rids[cache.kind].add(rid)
        if cache.pivot_cache_id:
            dropped_pivot_cache_ids.add(cache.pivot_cache_id)
        adapter.drop_part(cache_part)
        adapter.drop_rel_to(workbook, cache_part)
        dropped_parts.append(cache_part)
        if cache.name:
            dropped_cache_names.append(cache.name)
    if dropped_rids["slicer"] or dropped_rids["timeline"]:
        _remove_workbook_ext_entries(adapter, workbook, dropped_rids["slicer"] | dropped_rids["timeline"])
        for kind in ("slicer", "timeline"):
            _rewrite_book_caches(adapter, workbook, kind, dropped_rids[kind])
    if dropped_cache_names:
        adapter.remove_defined_names(dropped_cache_names)
    _clear_pivot_cache_ext(adapter, dropped_pivot_cache_ids)
    return dropped_cache_names


def prune_slicers(
    adapter: _Adapter,
    *,
    pivot_names: Iterable[str] = (),
    sheet_parts: Iterable[str] = (),
    objects: Iterable[tuple[str, str]] = (),
) -> PruneResult:
    """Remove slicers/timelines driven by ``pivot_names`` or living on ``sheet_parts``.

    A slicer whose cache drives several pivots stays when one of them stays;
    only the removed pivots leave its cache. Caches no remaining slicer or
    timeline uses are dropped with their workbook entries and defined names.
    """
    removed_pivots = {name.casefold() for name in pivot_names}
    removed_sheets = set(sheet_parts)
    explicit = {(kind.casefold(), name.casefold()) for kind, name in objects}
    result = PruneResult()
    if not removed_pivots and not removed_sheets and not explicit:
        return result
    caches = _discover_caches(adapter)
    discovered = _discover_objects(adapter, caches)
    workbook = adapter.workbook_part()
    workbook_rids = {target: rid for target, _kind, rid in adapter.relationships(workbook) if rid}

    to_remove, pruned_caches = _plan_removals(discovered, removed_pivots, removed_sheets, explicit)
    if not to_remove and not pruned_caches:
        return result

    dropped_parts = _drop_objects(adapter, to_remove)
    # Caches that keep serving a surviving pivot lose the removed pivot entries.
    for _part, (cache, gone) in pruned_caches.items():
        if cache.part.endswith(".bin"):
            _prune_cache_pivots_bin(adapter, cache, gone)
        else:
            _prune_cache_pivots_xml(adapter, cache, gone)
    dropped_cache_names = _drop_unused_caches(adapter, workbook, workbook_rids, to_remove, dropped_parts)

    result.removed_parts = list(dict.fromkeys([*dropped_parts, *adapter.dropped]))
    result.cache_names = dropped_cache_names
    return result


# -- dropping pivot tables themselves (both formats, through the adapter) --------


def _referenced_elsewhere(adapter: _Adapter, part: str) -> bool:
    """Whether a relationship of any other part targets ``part``."""
    for name in adapter.names():
        if not name.endswith(".rels") or name == _rels_path(part):
            continue
        source = name.replace("_rels/", "")[: -len(".rels")]
        try:
            rows = adapter.relationships(source)
        except ET.ParseError:
            return True
        if any(target == part for target, _kind, _rid in rows):
            return True
    return False


_SLICE_PIVOT_CACHE_TAG = re.compile(r"<([\w.-]+:)?pivotCache\b[^>]*?(?:/>|>.*?</(?:[\w.-]+:)?pivotCache\s*>)", re.S)
_SLICE_PIVOT_CACHES_BLOCK = re.compile(r"<([\w.-]+:)?pivotCaches\b[^>]*>(.*?)</(?:[\w.-]+:)?pivotCaches\s*>", re.S)


def _drop_pivot_cache_entry(workbook_xml: str, cache_id: int) -> str:
    def keep_unused(match: re.Match[str]) -> str:
        return "" if _xml_attr_value(match.group(0), "cacheId") == str(cache_id) else match.group(0)

    xml = _SLICE_PIVOT_CACHE_TAG.sub(keep_unused, workbook_xml)

    def drop_empty(match: re.Match[str]) -> str:
        return "" if not match.group(2).strip() else match.group(0)

    return _SLICE_PIVOT_CACHES_BLOCK.sub(drop_empty, xml)


def drop_xlsx_pivot_parts(adapter: _Adapter, pivots: list[Any], remaining_cache_ids: set[int]) -> None:
    """Drop XLSX pivot parts, their sheet relationships and unshared caches."""
    workbook = adapter.workbook_part()
    for pivot in pivots:
        part = pivot._part
        if part and pivot._sheet_part:
            adapter.drop_rel_to(pivot._sheet_part, part)
        if part:
            adapter.drop_part(part)
        cache_part = pivot._cache_part
        if not cache_part or pivot.cache_id in remaining_cache_ids:
            continue
        data = adapter.get(workbook)
        if data is not None:
            adapter.set(workbook, _drop_pivot_cache_entry(data.decode("utf-8"), pivot.cache_id).encode("utf-8"))
        adapter.drop_rel_to(workbook, cache_part)
        if _referenced_elsewhere(adapter, cache_part):
            continue
        records_part = pivot._records_part
        adapter.drop_part(cache_part)
        if records_part and not _referenced_elsewhere(adapter, records_part):
            adapter.drop_part(records_part)


def rewrite_xlsb_pivot_cache_ids(data: bytes, remaining: list[tuple[int, str]]) -> bytes:
    """Rebuild workbook.bin's pivot cache id list for the remaining caches."""
    found = list(records(data))
    begin = next((i for i, (record, _payload) in enumerate(found) if record.record_id == 0x180), None)
    if begin is None:
        return data
    end = next(i for i in range(begin, len(found)) if found[i][0].record_id == 0x181)
    start = found[begin][0].header_start
    stop = found[end][0].data_end
    if not remaining:
        return data[:start] + data[stop:]
    body = b"".join(
        build_record(0x182, struct.pack("<I", cache_id) + wide_string(rel_id)) + build_record(0x183)
        for cache_id, rel_id in sorted(remaining)
    )
    block = build_record(0x180) + body + build_record(0x181)
    return data[:start] + block + data[stop:]


def drop_xlsb_pivot_parts(adapter: _Adapter, pivots: list[Any], remaining_caches: dict[int, str]) -> None:
    """Drop XLSB pivot parts, their sheet relationships and unshared caches."""
    workbook = adapter.workbook_part()
    for pivot in pivots:
        part = pivot._part
        if part and pivot._sheet_part:
            adapter.drop_rel_to(pivot._sheet_part, part)
        if part:
            adapter.drop_part(part)
        cache_part = pivot._cache_part
        if not cache_part or pivot.cache_id in remaining_caches:
            continue
        adapter.drop_rel_to(workbook, cache_part)
        if _referenced_elsewhere(adapter, cache_part):
            continue
        records_part = pivot._records_part
        adapter.drop_part(cache_part)
        if records_part and not _referenced_elsewhere(adapter, records_part):
            adapter.drop_part(records_part)
