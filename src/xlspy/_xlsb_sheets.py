"""Add, remove, rename and reorder the sheets of an XLSB package.

Sheets are listed in ``xl/workbook.bin`` as BrtBundleSh records ([MS-XLSB]
2.4.304). Formulas never hold sheet names: they point into the ExternSheet
table (XTI entries with sheet indexes) and local names store the index of
their sheet. Renaming therefore only rewrites the BrtBundleSh record, while
removing or reordering sheets remaps those indexes, as Excel does: an XTI
entry of a removed sheet becomes ``-1`` (``#REF!``) and names local to it
are dropped.
"""

from __future__ import annotations

from collections.abc import Callable, Collection, Iterable, Mapping
from typing import TYPE_CHECKING, Any

from .exceptions import UnsupportedFeatureError
import posixpath
import re
import struct
from xml.etree import ElementTree as ET
from ._safe_xml import fromstring as safe_fromstring

from ._metadata import CT, PKG_REL, REL, element_bytes as _xml
from ._sheet_common import STATE_CODES, STATE_NAMES, check_sheet_state, next_sheet_part
from ._xlsb_formulas import SUP_SELF, FormulaContext, parsed_formula
from ._slicer_cleanup import dict_adapter, prune_slicers
from ._xlsb_metadata import read_wide, records, wide_string
from ._xlsb_pivots import decode_pivot_cache, decode_pivot_table
from ._xlsb_table_part import table_catalog
from .biff_utils import build_record
from .comments import rels_path as _part_rels_path
from .comments import resolve_part as _resolve_target
from .pivots import LoadedPivotTable
from .refs import check_sheet_name
from .updater_utils import (
    rename_formula_sheet_references,
    renamed_chart_parts,
    sheet_has_pivots,
)

if TYPE_CHECKING:
    from .updater_utils import ZipPackage

BUNDLE_SH = 0x9C
BOOK_VIEW = 0x9E
WORKSHEET_TYPE = "application/vnd.ms-excel.worksheet"
_DELETED = 1  # flag of a name slot left behind by FormulaContext.remove_name

# A worksheet as Excel writes an empty sheet: properties, dimension, one
# view, the default format, empty sheet data, print options and margins.
_EMPTY_SHEET = b"".join(
    (
        build_record(0x81),
        build_record(0x93, bytes.fromhex("c904020040000000000000ffffffffffffffff00000000")),
        build_record(0x94, bytes(16)),
        build_record(0x85),
        build_record(0x89, bytes.fromhex("dc0300000000000000000000000040000000640000000000000000000000")),
        build_record(0x98, struct.pack("<9I", 3, 0, 0, 0, 1, 0, 0, 0, 0)),
        build_record(0x8A),
        build_record(0x86),
        build_record(0x1E5, struct.pack("<iHHHBB", -1, 8, 300, 0, 0, 0)),
        build_record(0x91),
        build_record(0x92),
        build_record(0x1DD, struct.pack("<H", 0x10)),
        build_record(0x1DC, struct.pack("<6d", 0.7, 0.7, 0.75, 0.75, 0.3, 0.3)),
        build_record(0x82),
    )
)


class _Entry:
    __slots__ = ("old_index", "state", "tab_id", "rid", "name")

    def __init__(self, old_index: int | None, state: int, tab_id: int, rid: str, name: str) -> None:
        self.old_index = old_index
        self.state = state
        self.tab_id = tab_id
        self.rid = rid
        self.name = name

    def payload(self) -> bytes:
        return struct.pack("<II", self.state, self.tab_id) + wide_string(self.rid) + wide_string(self.name)


def _bundles(workbook: bytes) -> list[_Entry]:
    entries: list[Any] = []
    for record, payload in records(workbook):
        if record.record_id == BUNDLE_SH:
            state, tab_id = struct.unpack_from("<II", payload)
            rid, offset = read_wide(payload, 8)
            name, _ = read_wide(payload, offset)
            entries.append(_Entry(len(entries), state, tab_id, rid, name))
    return entries


def _rels_rows(package: Any, part: str) -> list[tuple[str, str]]:
    """``(resolved target, type)`` of a part's relationships."""
    path = _part_rels_path(part)
    if not package.has(path):
        return []
    rows = []
    for node in safe_fromstring(package.get(path)):
        target = node.get("Target")
        if target and node.get("TargetMode") != "External":
            rows.append((_resolve_target(part, target), node.get("Type", "")))
    return rows


def _xlsb_pivots_on_sheet(package: Any, sheet_path: str) -> list[LoadedPivotTable]:
    """The pivot tables related from a worksheet part, with their cache facts."""
    pivots: list[LoadedPivotTable] = []
    for part, kind in _rels_rows(package, sheet_path):
        if kind.rsplit("/", 1)[-1] != "pivotTable" or not part.endswith(".bin") or not package.has(part):
            continue
        facts = decode_pivot_table(package.get(part))
        cache_part = next(
            (t for t, k in _rels_rows(package, part) if k.rsplit("/", 1)[-1] == "pivotCacheDefinition"),
            None,
        )
        source_name = source_sheet = source_ref = None
        records_part = None
        if cache_part and package.has(cache_part):
            _names, source_name, source_sheet, source_ref, _shared = decode_pivot_cache(package.get(cache_part))
            records_part = next(
                (t for t, k in _rels_rows(package, cache_part) if k.rsplit("/", 1)[-1] == "pivotCacheRecords"),
                None,
            )
        pivots.append(
            LoadedPivotTable(
                name=str(facts["name"]),
                cache_id=int(facts["cache_id"]),
                location=str(facts["location"]),
                source_name=source_name,
                source_sheet=source_sheet,
                source_ref=source_ref,
                _part=part,
                _cache_part=cache_part,
                _records_part=records_part,
                _sheet_part=sheet_path,
            )
        )
    return pivots


def _next_id(taken: Collection[str | None], prefix: str) -> str:
    number = 1
    while f"{prefix}{number}" in taken:
        number += 1
    return f"{prefix}{number}"


class XlsbSheetsMixin:
    """Sheet management for ``XlsbUpdater``."""

    # Sheet name -> part path; set by the updater's loader.
    _sheets: dict[str, str]

    if TYPE_CHECKING:
        # Provided by XlsbUpdater.
        _package: ZipPackage
        _chartsheets: set[str]

        def _apply_parts(self, parts: Mapping[str, Any], removed: Iterable[str] = ()) -> None: ...
        def _invalidate_calculation(self, updates: Any, removed: Any) -> Any: ...

    def get_sheet_states(self) -> dict[str, str]:
        """Sheet visibility (``visible``, ``hidden`` or ``veryHidden``) by name."""
        return {
            entry.name: STATE_NAMES.get(entry.state, "visible")
            for entry in _bundles(self._package.get("xl/workbook.bin"))
        }

    def get_active_sheet(self) -> int:
        """Index of the sheet Excel shows when the workbook opens."""
        for record, payload in records(self._package.get("xl/workbook.bin")):
            if record.record_id == BOOK_VIEW and len(payload) >= 28:
                active: int = struct.unpack_from("<I", payload, 24)[0]
                return active
        return 0

    def add_sheet(self, name: str, index: int | None = None, *, state: str = "visible") -> str:
        """Add an empty worksheet at ``index`` (default: last); return its part path."""
        check_sheet_name(name, self._sheets)
        check_sheet_state(state)
        workbook = self._package.get("xl/workbook.bin")
        entries = _bundles(workbook)
        path = next_sheet_part(self._package.names(), "bin")

        rels_path = "xl/_rels/workbook.bin.rels"
        rels = safe_fromstring(self._package.get(rels_path))
        rid = _next_id({node.get("Id") for node in rels}, "rId")
        ET.SubElement(
            rels,
            f"{{{PKG_REL}}}Relationship",
            {
                "Id": rid,
                "Type": REL + "/worksheet",
                "Target": posixpath.relpath(path, "xl"),
            },
        )
        types = safe_fromstring(self._package.get("[Content_Types].xml"))
        ET.SubElement(types, f"{{{CT}}}Override", {"PartName": "/" + path, "ContentType": WORKSHEET_TYPE})

        tab_id = max((entry.tab_id for entry in entries), default=0) + 1
        new = _Entry(None, STATE_CODES[state], tab_id, rid, name)
        index = len(entries) if index is None else max(0, min(index, len(entries)))
        entries.insert(index, new)
        parts = {
            path: _EMPTY_SHEET,
            rels_path: _xml(rels),
            "[Content_Types].xml": _xml(types),
        }
        parts["xl/workbook.bin"] = self._rewrite_sheet_list(workbook, entries, parts)
        self._apply_parts(parts)
        self._sheets = {entry.name: (path if entry is new else self._sheets[entry.name]) for entry in entries}
        return path

    def remove_sheet(self, name: str) -> None:
        """Remove a sheet, its part and its relationships.

        References to it become ``#REF!`` and names local to it are dropped.
        """
        path = self._sheets.get(name)
        if path is None:
            raise KeyError(f"Worksheet not found: {name}")
        if len(self._sheets) == 1:
            raise ValueError("a workbook must keep at least one sheet")

        package = self._package
        # Pivots on the sheet go with it (caches too, unless shared); a pivot
        # elsewhere that reads from this sheet blocks the removal.
        pivots_on_sheet = _xlsb_pivots_on_sheet(package, path)
        removed_tables = {
            table_name.casefold()
            for table_name, _columns, owner in table_catalog(
                package.names(),
                lambda part: package.get(part) if package.has(part) else None,
                sheets=self._sheets,
            ).values()
            if owner is not None and owner.casefold() == name.casefold()
        }
        remaining_caches: dict[int, str] = {}
        for other_path in self._sheets.values():
            if other_path == path:
                continue
            for other_pivot in _xlsb_pivots_on_sheet(package, other_path):
                by_sheet = other_pivot.source_sheet and other_pivot.source_sheet.casefold() == name.casefold()
                by_table = other_pivot.source_name and other_pivot.source_name.casefold() in removed_tables
                if by_sheet or by_table:
                    raise UnsupportedFeatureError(
                        f"sheet {name!r} is the source of pivot {other_pivot.name!r}; removing it is not supported yet"
                    )
                if other_pivot._cache_part:
                    remaining_caches[other_pivot.cache_id] = other_pivot._cache_part
        if sheet_has_pivots(package, path) and not pivots_on_sheet:
            raise UnsupportedFeatureError(f"sheet {name!r} holds pivot tables; removing it is not supported yet")

        parts: dict[str, Any] = {}
        dropped: list[str] = []
        if pivots_on_sheet:
            from .workbook._objects import _Package, _resolve_part_target
            from .workbook._pivot_edit import _drop_xlsb_pivot, _rewrite_xlsb_pivot_cache_ids

            staged = _Package(self)
            rel_by_target: dict[str, str] = {}
            for node in staged.rels("xl/workbook.bin"):
                target = node.get("Target")
                if target and node.get("TargetMode") != "External":
                    rel_by_target[_resolve_part_target("xl/workbook.bin", target)] = node.get("Id") or ""
            for pivot in pivots_on_sheet:
                _drop_xlsb_pivot(staged, pivot, remaining_caches)
            remaining_pairs = [
                (cache_id, rel_by_target[part]) for cache_id, part in remaining_caches.items() if part in rel_by_target
            ]
            staged.set(
                "xl/workbook.bin",
                _rewrite_xlsb_pivot_cache_ids(staged.require("xl/workbook.bin"), remaining_pairs),
            )
            staged.commit()

        # Table slicers and pivot slicers/timelines on the sheet go with it,
        # and so do the workbook-level caches only they used.
        adapter = dict_adapter(package, parts, dropped, sheet_names=list(self._sheets))
        prune_slicers(adapter, sheet_parts={path})
        adapter.flush_types()

        workbook = parts.get("xl/workbook.bin") or package.get("xl/workbook.bin")
        entries = _bundles(workbook)
        removed = next(entry for entry in entries if entry.name == name)
        entries.remove(removed)

        rels_path = "xl/_rels/workbook.bin.rels"
        rels = safe_fromstring(parts.get(rels_path) or package.get(rels_path))
        for node in list(rels):
            if node.get("Id") == removed.rid:
                rels.remove(node)
        types = safe_fromstring(parts.get("[Content_Types].xml") or package.get("[Content_Types].xml"))
        for node in list(types):
            if node.get("PartName") == "/" + path:
                types.remove(node)
        parts[rels_path] = _xml(rels)
        parts["[Content_Types].xml"] = _xml(types)
        parts["xl/workbook.bin"] = self._rewrite_sheet_list(workbook, entries, parts)
        if path not in dropped:
            dropped.append(path)
        sheet_rels = posixpath.join(posixpath.dirname(path), "_rels", posixpath.basename(path) + ".rels")
        if package.has(sheet_rels) and sheet_rels not in dropped:
            dropped.append(sheet_rels)
        removed_parts: list[str] = []
        self._invalidate_calculation(parts, removed_parts)
        self._apply_parts(parts, dropped + removed_parts)
        del self._sheets[name]
        self._chartsheets.discard(name)

    def rename_sheet(self, old: str, new: str) -> None:
        """Rename sheet ``old`` to ``new``; raises KeyError when ``old`` is absent."""
        if old not in self._sheets:
            raise KeyError(f"Worksheet not found: {old}")
        if old == new:
            return
        check_sheet_name(new, [name for name in self._sheets if name != old])
        workbook = self._package.get("xl/workbook.bin")
        entries = _bundles(workbook)
        for entry in entries:
            if entry.name == old:
                entry.name = new
        parts = renamed_chart_parts(self._package, old, new)
        for name in self._package.names():
            if re.fullmatch(r"xl/worksheets/sheet[^/]*\.bin", name):
                data = self._package.get(name)
                updated = _rename_hyperlink_locations(data, old, new)
                if updated != data:
                    parts[name] = updated
        parts["xl/workbook.bin"] = self._rewrite_sheet_list(workbook, entries, parts)
        self._apply_parts(parts)
        self._sheets = {(new if name == old else name): path for name, path in self._sheets.items()}
        if old in self._chartsheets:
            self._chartsheets.discard(old)
            self._chartsheets.add(new)

    def reorder_sheets(self, order: Iterable[str]) -> None:
        """Put the sheets in ``order`` (every sheet name, once)."""
        order = list(order)
        if sorted(order) != sorted(self._sheets):
            raise ValueError("order must list every sheet exactly once")
        workbook = self._package.get("xl/workbook.bin")
        by_name = {entry.name: entry for entry in _bundles(workbook)}
        entries = [by_name[name] for name in order]
        # Entries read from workbook.bin always carry their old index.
        old_indexes = [entry.old_index for entry in entries]
        if old_indexes == sorted(index for index in old_indexes if index is not None):
            return
        parts: dict[str, Any] = {}
        parts["xl/workbook.bin"] = self._rewrite_sheet_list(workbook, entries, parts)
        removed: list[str] = []
        self._invalidate_calculation(parts, removed)
        self._apply_parts(parts, removed)
        self._sheets = {name: self._sheets[name] for name in order}

    def set_sheet_state(self, name: str, state: str) -> None:
        """Set a sheet to ``"visible"``, ``"hidden"`` or ``"veryHidden"``."""
        check_sheet_state(state)
        workbook = self._package.get("xl/workbook.bin")
        entries = _bundles(workbook)
        entry = next((entry for entry in entries if entry.name == name), None)
        if entry is None:
            raise KeyError(f"Worksheet not found: {name}")
        if entry.state == STATE_CODES[state]:
            return
        entry.state = STATE_CODES[state]
        self._apply_parts({"xl/workbook.bin": self._rewrite_sheet_list(workbook, entries, {})})

    def set_active_sheet(self, index: int) -> None:
        """Make the sheet at 0-based ``index`` the active one."""
        workbook = self._package.get("xl/workbook.bin")
        entries = _bundles(workbook)
        if not 0 <= index < len(entries):
            raise IndexError("active sheet index out of range")
        updated = _patch_book_views(workbook, lambda first, current: (min(first, index), index))
        if updated != workbook:
            self._apply_parts({"xl/workbook.bin": updated})

    def _rewrite_sheet_list(self, workbook: bytes, entries: list[_Entry], parts: Mapping[str, Any]) -> bytes:
        """``workbook.bin`` with the BrtBundleSh records of ``entries``.

        Sheet indexes in the ExternSheet table, local names and book views are
        remapped from the old to the new positions.
        """
        old_names = [entry.name for entry in _bundles(workbook)]
        mapping = {entry.old_index: new for new, entry in enumerate(entries) if entry.old_index is not None}
        identity = all(old == new for old, new in mapping.items()) and len(mapping) == len(old_names)
        if not identity:
            context = FormulaContext(old_names, workbook)
            _remap_context(context, mapping)
            context._sheets = [entry.name for entry in entries]
            workbook = context.write_workbook(workbook)
        output: list[Any] = []
        wrote = False
        for record, payload in records(workbook):
            if record.record_id == BUNDLE_SH:
                if not wrote:
                    output.extend(build_record(BUNDLE_SH, entry.payload()) for entry in entries)
                    wrote = True
                continue
            output.append(workbook[record.header_start : record.data_end])
        workbook = b"".join(output)
        if not identity:
            count = len(entries)

            def remap_view(first: int, current: int) -> tuple[int, int]:
                current = mapping.get(current, min(current, count - 1))
                first = mapping.get(first, 0)
                # The active sheet must be visible.
                if entries[current].state != 0:
                    current = next((i for i, entry in enumerate(entries) if entry.state == 0), 0)
                return min(first, current), current

            workbook = _patch_book_views(workbook, remap_view)
        return workbook


def _rename_hyperlink_locations(data: bytes, old: str, new: str) -> bytes:
    output: list[bytes] = []
    changed = False
    for record, payload in records(data):
        if record.record_id == 0x1EE:
            updated = _rename_hlink_payload(payload, old, new)
            changed = changed or updated != payload
            output.append(build_record(0x1EE, updated))
        else:
            output.append(data[record.header_start : record.data_end])
    return b"".join(output) if changed else data


def _rename_hlink_payload(payload: bytes, old: str, new: str) -> bytes:
    if len(payload) < 16:
        return payload
    try:
        relationship, first = read_wide(payload, 16)
        location, second = read_wide(payload, first)
        tooltip, third = read_wide(payload, second)
        display, end = read_wide(payload, third)
    except (ValueError, UnicodeDecodeError, struct.error):
        return payload
    renamed_location = rename_formula_sheet_references(location, old, new)
    renamed_display = (
        rename_formula_sheet_references(display, old, new) if not relationship and display == location else display
    )
    if renamed_location == location and renamed_display == display:
        return payload
    return (
        payload[:16]
        + wide_string(relationship)
        + wide_string(renamed_location)
        + wide_string(tooltip)
        + wide_string(renamed_display)
        + payload[end:]
    )


def _remap_context(context: FormulaContext, mapping: dict[int, int]) -> None:
    links = context.links
    remapped = []
    for entry in context.xti:
        if isinstance(entry, tuple):
            link, first, last = entry
            if link < len(links) and links[link] == SUP_SELF and first >= 0 and last >= 0:
                first, last = mapping.get(first, -1), mapping.get(last, -1)
                if first < 0 or last < 0:
                    first = last = -1
                elif first > last:
                    first, last = last, first
            entry = (link, first, last)
        remapped.append(entry)
    context.xti = remapped
    for index, name in enumerate(context.names):
        if not isinstance(name.scope, int):
            continue
        new_scope = mapping.get(name.scope)
        if new_scope is None:
            # As Excel does: a name local to a removed sheet is dropped. The
            # slot stays, because formulas refer to names by position.
            placeholder = f"_xlspy_deleted_{index}_{len(context.names)}"
            name.name, name.flags, name.scope, name.definition = placeholder, _DELETED, None, None
            name.raw = (
                struct.pack("<IBI", _DELETED, 0, 0xFFFFFFFF)
                + wide_string(placeholder)
                + parsed_formula(b"\x1c\x1d")
                + b"\xff" * 4
            )
            continue
        name.scope = new_scope
        if name.raw is not None:
            raw = bytearray(name.raw)
            struct.pack_into("<I", raw, 5, new_scope)
            name.raw = bytes(raw)


def _patch_book_views(workbook: bytes, change: Callable[[int, int], tuple[int, int]]) -> bytes:
    output: list[Any] = []
    for record, payload in records(workbook):
        if record.record_id == BOOK_VIEW and len(payload) >= 28:
            first, current = struct.unpack_from("<II", payload, 20)
            first, current = change(first, current)
            value = bytearray(payload)
            struct.pack_into("<II", value, 20, first, current)
            output.append(build_record(BOOK_VIEW, bytes(value)))
        else:
            output.append(workbook[record.header_start : record.data_end])
    return b"".join(output)
