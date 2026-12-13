"""Opt-in XLSB template features. Bulk data loops never call these codecs."""

from __future__ import annotations

from typing import TYPE_CHECKING, Any, cast

from .exceptions import InvalidFileError, UnsupportedFeatureError
from collections.abc import Callable, Iterable, Mapping, Sequence
import datetime
from decimal import Decimal
import math
import numbers
import struct
from xml.etree import ElementTree as ET
from ._safe_xml import fromstring as safe_fromstring

from ._metadata import (
    CT,
    REL,
    PKG_REL,
    HYPERLINK_TYPE,
    DefinedName,
    SheetProtection,
    WorkbookProtection,
    cell_ref,
)
from ._metadata_part import METADATA_BIN
from ._text import check_cell_text
from ._xlsb_metadata import (
    _XLSB_COMMENTS_TYPE,
    LEGACY_DRAWING,
    SHEET_PROTECTION,
    SHEET_PROTECTION_ISO,
    BOOK_PROTECTION,
    BOOK_PROTECTION_ISO,
    records,
    replace_records,
    parse_comments,
    comments_bin,
    wide_string,
    read_wide,
    sheet_protection_bin,
    workbook_protection_bin,
    check_merged_refs,
    request_recalculation,
)
from ._xlsb_formulas import FormulaContext, formula_cell
from ._xlsb_table_part import table_catalog
from ._edit_base import SheetEditMixin
from . import _accel
from .biff_utils import build_record, iter_records
from .comments import (
    Comment,
    NotePartsEdit,
    V,
    VML_TYPE,
    comment_part_targets,
    find_comment_parts,
    normalize_comments,
    vml_xml,
    rels_path,
    resolve_part,
)
from .threaded_comments import (
    classic_comments_only,
    find_person_part,
    find_threaded_part,
    is_threaded_companion,
    normalize_threaded_comments,
    read_persons,
    read_threaded_comments,
    threaded_comments_xml,
    threaded_companion_changes,
    write_people_part,
    write_threaded_part,
)
from .excel_dates import datetime_to_serial
from .formulas import ArrayFormula, DataTableFormula, Formula
from .refs import column_label, parse_cell_range
from .updater_utils import normalize_merges
from .writer import _hlink_payload
from .hyperlinks import Hyperlink
from ._xlsb_validation import BRT_BEGIN_DVALS, BRT_DVAL, BRT_END_DVALS, validations_bin
from .data_validation import DataValidation
from ._xlsb_cf import conditional_formats_bin, insert_extension, without_conditional_formats


_MERGE_RECORDS = frozenset({0xB0, 0xB1, 0xB2})


def _scan_sheet(data: bytes) -> tuple[Any, ...]:
    """What ``update_cells`` needs of a sheet, from one pass over its records (a
    sheet has a record per cell): the start and end of BrtBeginSheetData, the
    start of BrtEndSheetData, ``(start, row)`` of its row records, the merged
    ranges and formula group ranges as ``(r1, r2, c1, c2)``, the first BrtWsDim as
    ``(start, end, range)`` or None, and the cells' ``(c1, r1, c2, r2)`` or None.

    The twin of the native ``xlsb_sheet_scan``, which leaves anything unusual here.
    """
    if _accel.xlsb_sheet_scan is not None:
        scanned: tuple[Any, ...] | None = _accel.xlsb_sheet_scan(data)
        if scanned is not None:
            return scanned
    begin = None
    end = None
    rows = []
    merges: list[tuple[int, ...]] = []
    groups: list[tuple[int, ...]] = []
    dimension = None
    current_row = None
    previous_column = -1
    bounds: list[int] | None = None
    unpack = struct.Struct("<I").unpack_from
    unpack_range = struct.Struct("<IIII").unpack_from
    for record in iter_records(data):
        kind, start, length = record.record_id, record.data_start, record.length
        if kind > 0x12:
            if kind == 0x91:
                begin = begin or (record.header_start, record.data_end)
            elif kind == 0x92:
                end = record.header_start if end is None else end
            elif kind == 0x94 and dimension is None:
                if length != 16:
                    raise InvalidFileError("XLSB dimension record has the wrong size")
                dimension = (record.header_start, record.data_end, unpack_range(data, start))
            elif kind == 0xB0 or 0x1AA <= kind <= 0x1AC:
                if length < 16:
                    raise InvalidFileError(f"XLSB record 0x{kind:X} is cut short")
                (merges if kind == 0xB0 else groups).append(unpack_range(data, start))
            continue
        if begin is None or end is not None:
            continue
        if kind == 0:
            if length < 4:
                raise InvalidFileError("XLSB row record is cut short")
            current_row = unpack(data, start)[0]
            previous_column = -1
            rows.append((record.header_start, current_row))
        elif current_row is not None:
            if kind >= 0xC:
                column = previous_column + 1
            elif length < 4:
                raise InvalidFileError("XLSB cell record is cut short")
            else:
                column = unpack(data, start)[0]
            previous_column = column
            if column < 16384:
                if bounds is None:
                    bounds = [column, current_row, column, current_row]
                else:
                    bounds = [
                        min(bounds[0], column),
                        min(bounds[1], current_row),
                        max(bounds[2], column),
                        max(bounds[3], current_row),
                    ]
    if begin is None or end is None:
        raise InvalidFileError("XLSB worksheet has no complete sheet data")
    return begin[0], begin[1], end, rows, merges, groups, dimension, bounds and tuple(bounds)


# Worksheet records that follow the merged cells / the hyperlinks in schema
# order ([MS-XLSB] 2.1.7.62): a new block is inserted before the first one found.
_BRT_AFTER_HYPERLINKS = (0x1DD, 0x1DC, 0x1DE, 0x1DF, 0x188, 0x18A, 0x226, 0x227, 0x294, 0x82)
_AFTER_MERGES = (0x1CD, 0x23D, 0x1EE) + _BRT_AFTER_HYPERLINKS


class XlsbEditMixin(SheetEditMixin):
    # Tables the save in progress adds or changes, planned before any formula is written
    # (see _xlsb_tables).
    _pending_tables: tuple = ()
    # ``(id, name)`` of the tables the save removes: their names are free for a table added in
    # the same save, and a new formula that still names one is refused.
    _pending_removed_tables: tuple = ()
    # A replacement caches a formula context over workbook.bin; any later write
    # of that part makes it stale.
    if TYPE_CHECKING:
        _replace_formula_context: FormulaContext | None

    def _apply_parts(self, parts: Mapping[str, Any], removed: Iterable[str] = ()) -> None:
        if "xl/workbook.bin" in parts or "xl/workbook.bin" in removed:
            self._replace_formula_context = None
        super()._apply_parts(parts, removed)

    def set_pending_tables(self, pending: Iterable[Any], removed: Iterable[tuple[int, str]] = ()) -> None:
        """The tables a save is about to write, each with its id (empty when the save is done)."""
        self._pending_tables = tuple(pending)
        self._pending_removed_tables = tuple(removed)

    # Set by XlsbUpdater; None until the shared strings part is read.
    _shared_strings_data: bytes | None

    if TYPE_CHECKING:
        from .data_validation import DataValidation
        from .hyperlinks import Hyperlink
        from .threaded_comments import ThreadedComment
        from .updater_utils import DiskStringIndex

        # Provided by XlsbUpdater.
        _sheets: dict[str, str]
        _date_1904: bool
        _shared_strings_loaded: bool
        _shared_strings_total: int
        _stream_shared_strings: DiskStringIndex | None

        def _part_or_none(self, path: str) -> bytes | None: ...

    def _sheet_bin(self, sheet_name: str) -> tuple[str, bytes]:
        try:
            path = self._sheets[sheet_name]
        except KeyError as exc:
            raise KeyError(f"Worksheet not found: {sheet_name}") from exc
        data = self._package.get(path)
        if not any(record.record_id == 0x91 for record, _ in records(data)):
            raise ValueError(f"{sheet_name!r} is not a worksheet")
        return path, data

    def get_comments(self, sheet_name: str) -> dict[str, Comment]:
        """The classic notes of a sheet, keyed by cell reference.

        The compatibility notes of Excel 365 conversations are not included;
        use `get_threaded_comments` for those.
        """
        path, _ = self._sheet_bin(sheet_name)
        _, _, parts = find_comment_parts(self._package.get, self._package.names(), path)
        return (
            classic_comments_only(parse_comments(self._package.get(parts["comments"][0]))[0])
            if "comments" in parts
            else {}
        )

    def get_threaded_comments(self, sheet_name: str) -> dict[str, ThreadedComment]:
        """Read the sheet's Excel 365 conversations, keyed by cell reference."""
        path, _ = self._sheet_bin(sheet_name)
        names = self._package.names()
        part = find_threaded_part(self._package.get, names, path)
        if part is None:
            return {}
        people_part = find_person_part(self._package.get, names, "xl/workbook.bin")
        people = read_persons(self._package.get(people_part[0])) if people_part is not None else {}
        return read_threaded_comments(self._package.get(part[0]), people)

    def set_comments(self, sheet_name: str, comments: Mapping[str, Comment | None]) -> None:
        """Add or replace notes on a sheet, keyed by cell reference; None removes one."""
        path, data = self._sheet_bin(sheet_name)
        changes = normalize_comments(comments, allow_none=True)
        check_merged_refs(data, [ref for ref, value in changes.items() if value is not None])
        names = self._package.names()
        legacy = [read_wide(p)[0] for r, p in records(data) if r.record_id == LEGACY_DRAWING]
        if len(legacy) > 1:
            raise ValueError("unsupported legacy drawing relationship")
        rp, relationships, parts = find_comment_parts(self._package.get, names, path, legacy[0] if legacy else None)
        for node in relationships:
            if node.get("Type", "").rsplit("/", 1)[-1] in {"threadedComment", "threadedComments"}:
                root = safe_fromstring(self._package.get(resolve_part(path, node.attrib["Target"])))
                occupied = {cell_ref(n.attrib["ref"]) for n in root if "ref" in n.attrib}
                if any(ref in occupied and value is not None for ref, value in changes.items()):
                    raise ValueError("a classic note cannot replace a threaded comment")
        current = parse_comments(self._package.get(parts["comments"][0]))[0] if "comments" in parts else {}
        changes = {ref: value for ref, value in changes.items() if value is not None or ref in current}
        if not changes:
            return
        for other in self._sheets.values():
            if other == path:
                continue
            other_parts = comment_part_targets(self._package.get, names, other)
            if any(p[0] in other_parts for p in parts.values()):
                raise ValueError("comment/VML parts shared by sheets cannot be edited")
        if legacy and "vmlDrawing" not in parts:
            raise ValueError("unsupported legacy drawing relationship")
        edit = NotePartsEdit(path, relationships, parts, names)
        cp = edit.ensure("comments", "xl/comments", "comment", "bin")
        vp = edit.ensure("vmlDrawing", "xl/drawings", "commentsDrawing", "vml")
        note_data = comments_bin(changes, self._package.get(cp) if cp in names else None, part=cp)
        drawing = vml_xml(changes, self._package.get(vp) if vp in names else None)
        remaining = parse_comments(note_data)[0]
        types = safe_fromstring(self._package.get("[Content_Types].xml"))
        updates: dict[str, Any] = {cp: note_data, vp: drawing}
        removed: list[str] = []
        if remaining:
            if not any(node.get("PartName") == "/" + cp for node in types):
                ET.SubElement(types, f"{{{CT}}}Override", {"PartName": "/" + cp, "ContentType": _XLSB_COMMENTS_TYPE})
        else:
            edit.drop(cp, "comments", types, updates, removed)
        if any(node.tag == f"{{{V}}}shape" for node in safe_fromstring(drawing).iter()):
            if not any(node.get("PartName") == "/" + vp or node.get("Extension") == "vml" for node in types):
                ET.SubElement(types, f"{{{CT}}}Override", {"PartName": "/" + vp, "ContentType": VML_TYPE})
            if not legacy:
                data = replace_records(
                    data,
                    {LEGACY_DRAWING},
                    build_record(LEGACY_DRAWING, wide_string(parts["vmlDrawing"][1])),
                    before=(0x228, 0x229, 0x27F, 0x294, 0x82),
                )
        else:
            edit.drop(vp, "vmlDrawing", types, updates, removed)
            data = replace_records(data, {LEGACY_DRAWING}, before=(0x82,))
        updates[path] = data
        if len(relationships):
            updates[rp] = ET.tostring(relationships, encoding="utf-8")
        elif rp in names:
            removed.append(rp)
        updates["[Content_Types].xml"] = ET.tostring(types, encoding="utf-8")
        self._apply_parts(updates, removed)

    def set_threaded_comments(self, sheet_name: str, comments: Mapping[str, ThreadedComment | None]) -> None:
        """Set selected Excel 365 conversations; None removes a conversation.

        The parts are the same XML parts an XLSX workbook carries; the classic
        companion notes are the binary comments part of this format, linked
        from the sheet by its legacy-drawing record. Everything else mirrors
        the XLSX updater.
        """
        path, data = self._sheet_bin(sheet_name)
        changes = normalize_threaded_comments(comments, allow_none=True)
        if not changes:
            return
        check_merged_refs(data, [ref for ref, value in changes.items() if value is not None])
        names = set(self._package.names())
        legacy = [read_wide(p)[0] for r, p in records(data) if r.record_id == LEGACY_DRAWING]
        if len(legacy) > 1:
            raise ValueError("unsupported legacy drawing relationship")
        legacy_rid: str | None = legacy[0] if legacy else None
        rp, relationships, parts = find_comment_parts(self._package.get, names, path, legacy_rid)
        existing_comments = parse_comments(self._package.get(parts["comments"][0]))[0] if "comments" in parts else {}
        classic_notes = {
            ref: comment for ref, comment in existing_comments.items() if not is_threaded_companion(comment)
        }
        replaced = [ref for ref, thread in changes.items() if thread is not None and ref in classic_notes]
        if replaced:
            raise ValueError(f"a threaded comment cannot replace the classic note on {replaced[0]}")

        threaded = find_threaded_part(self._package.get, names, path)
        people_part = find_person_part(self._package.get, names, "xl/workbook.bin")
        people = read_persons(self._package.get(people_part[0])) if people_part is not None else {}
        current_threads = read_threaded_comments(self._package.get(threaded[0]), people) if threaded is not None else {}
        updated_threads = dict(current_threads)
        for ref, thread in changes.items():
            if thread is None:
                updated_threads.pop(ref, None)
            else:
                updated_threads[ref] = thread
        updated_data = None
        if updated_threads:
            updated_data, _ = threaded_comments_xml(
                updated_threads,
                existing=self._package.get(threaded[0]) if threaded is not None else None,
                changed=set(changes),
                persons=people,
                scope=path,
            )

        updates: dict[str, Any] = {}
        removed: list[str] = []
        types = safe_fromstring(self._package.get("[Content_Types].xml"))
        companion_changes = threaded_companion_changes(changes, existing_comments)
        if companion_changes:
            data = self._write_xlsb_threaded_companions(
                path, data, parts, relationships, names, legacy_rid, types, updates, removed, companion_changes
            )
            updates[path] = data
        write_threaded_part(
            sheet_path=path,
            names=names,
            relationships=relationships,
            threaded=threaded,
            updated_threads=updated_threads,
            updated_data=updated_data,
            types=types,
            updates=updates,
            removed=removed,
        )
        write_people_part(
            get=self._package.get,
            sheet_paths=self._sheets.values(),
            sheet_path=path,
            names=names,
            people=people,
            people_part=people_part,
            updated_threads=updated_threads,
            types=types,
            updates=updates,
            removed=removed,
            workbook_rels_path="xl/_rels/workbook.bin.rels",
        )
        if len(relationships):
            updates[rp] = ET.tostring(relationships, encoding="utf-8")
        elif rp in names:
            removed.append(rp)
        updates["[Content_Types].xml"] = ET.tostring(types, encoding="utf-8")
        self._apply_parts(updates, removed)

    def _write_xlsb_threaded_companions(
        self,
        path: str,
        data: bytes,
        parts: dict[str, tuple[str, str]],
        relationships: Any,
        names: set[str],
        legacy_rid: str | None,
        types: Any,
        updates: dict[str, Any],
        removed: list[str],
        companion_changes: Mapping[str, Comment | None],
    ) -> bytes:
        """Write the binary companion notes; returns the sheet bytes after the legacy record."""
        if legacy_rid is not None and "vmlDrawing" not in parts:
            raise ValueError("unsupported legacy drawing relationship")
        for other_path in self._sheets.values():
            if other_path == path:
                continue
            other_parts = comment_part_targets(self._package.get, names, other_path)
            if any(value[0] in other_parts for value in parts.values()):
                raise ValueError("comment/VML parts shared by sheets cannot be edited")
        edit = NotePartsEdit(path, relationships, parts, names)
        cp = edit.ensure("comments", "xl/comments", "comment", "bin")
        vp = edit.ensure("vmlDrawing", "xl/drawings", "commentsDrawing", "vml")
        note_data = comments_bin(companion_changes, self._package.get(cp) if cp in names else None, part=cp)
        drawing = vml_xml(companion_changes, self._package.get(vp) if vp in names else None)
        remaining = parse_comments(note_data)[0]
        if remaining:
            updates[cp] = note_data
            if not any(node.get("PartName") == "/" + cp for node in types):
                ET.SubElement(types, f"{{{CT}}}Override", {"PartName": "/" + cp, "ContentType": _XLSB_COMMENTS_TYPE})
        else:
            edit.drop(cp, "comments", types, updates, removed)
        if any(node.tag == f"{{{V}}}shape" for node in safe_fromstring(drawing).iter()):
            updates[vp] = drawing
            if not any(node.get("PartName") == "/" + vp or node.get("Extension") == "vml" for node in types):
                ET.SubElement(types, f"{{{CT}}}Override", {"PartName": "/" + vp, "ContentType": VML_TYPE})
            if not legacy_rid:
                data = replace_records(
                    data,
                    {LEGACY_DRAWING},
                    build_record(LEGACY_DRAWING, wide_string(parts["vmlDrawing"][1])),
                    before=(0x228, 0x229, 0x27F, 0x294, 0x82),
                )
        else:
            edit.drop(vp, "vmlDrawing", types, updates, removed)
            data = replace_records(data, {LEGACY_DRAWING}, before=(0x82,))
        return data

    def _context(self, workbook: bytes | None, parts: Callable[[str], bytes | None] | None = None) -> FormulaContext:
        """A formula context over ``workbook`` whose structured references see this package's tables."""
        live = {pending.name.casefold() for pending in self._pending_tables}
        removed = frozenset(name.casefold() for _, name in self._pending_removed_tables) - live
        return FormulaContext(
            self._sheets,
            workbook,
            parts,
            tables=self._table_catalog,
            removed_tables=removed,
        )

    def _table_catalog(self) -> dict[int, tuple[str, list[str], str | None]]:
        """The package's tables, and those the save in progress adds or changes, by id."""
        catalog = table_catalog(self._package.names(), self._part_or_none, sheets=self._sheets)
        for ident, _ in self._pending_removed_tables:
            catalog.pop(ident, None)
        for pending in self._pending_tables:
            if pending.columns is not None:  # a header that cannot be read is refused by the save itself
                catalog[pending.ident] = (pending.name, pending.columns, pending.sheet)
        return catalog

    def get_defined_names(self) -> list[DefinedName]:
        """The workbook's defined names."""
        return self._context(self._package.get("xl/workbook.bin"), self._part_or_none).defined_names()

    def set_defined_name(self, definition: DefinedName) -> None:
        """Add a defined name, replacing one with the same name and scope."""
        self.set_defined_names([definition])

    def set_defined_names(self, definitions: Iterable[DefinedName]) -> None:
        """Add many defined names in one workbook rewrite (linear, not quadratic)."""
        definitions = list(definitions)
        for definition in definitions:
            if not isinstance(definition, DefinedName):
                raise TypeError("definition must be DefinedName")
        if not definitions:
            return
        sheets = list(self._sheets)
        resolved = [self._resolve_defined_name(definition, sheets) for definition in definitions]
        original = self._package.get("xl/workbook.bin")
        context = self._context(original)
        for definition in resolved:
            context.set_name(definition)
        updates = {"xl/workbook.bin": context.write_workbook(original)}
        removed: list[str] = []
        self._invalidate_calculation(updates, removed)
        self._apply_parts(updates, removed)

    def remove_defined_name(self, name: str, scope: str | None = None) -> None:
        """Remove a defined name; with ``scope``, the one local to that sheet."""
        self.remove_defined_names([(name, scope)])

    def remove_defined_names(self, names: Iterable[tuple[str, str | None]]) -> None:
        """Remove many defined names in one workbook rewrite."""
        names = list(names)
        if not names:
            return
        for _name, scope in names:
            if scope is not None and scope not in self._sheets:
                raise KeyError(f"Worksheet not found: {scope}")
        original = self._package.get("xl/workbook.bin")
        context = self._context(original)
        changed = False
        for name, scope in names:
            if context.remove_name(name, scope):
                changed = True
        if not changed:
            return
        updates = {"xl/workbook.bin": context.write_workbook(original)}
        removed: list[str] = []
        self._invalidate_calculation(updates, removed)
        self._apply_parts(updates, removed)

    def set_sheet_protection(self, sheet_name: str, protection: SheetProtection) -> None:
        """Set or replace the protection of a sheet."""
        if not isinstance(protection, SheetProtection):
            raise TypeError("protection must be SheetProtection")
        path, data = self._sheet_bin(sheet_name)
        data = replace_records(
            data,
            {SHEET_PROTECTION, SHEET_PROTECTION_ISO},
            sheet_protection_bin(protection),
            before=(0xA1, 0xB1, 0x1CD, 0x1EE, 0x1DC, 0x226, 0x227, 0x294, 0x82),
        )
        self._apply_parts({path: data})

    def set_merged_cells(self, sheet_name: str, ranges: Iterable[str]) -> None:
        """Replace the sheet's merged ranges with ``ranges`` (A1 range strings)."""

        path, data = self._sheet_bin(sheet_name)
        refs = normalize_merges(list(ranges))
        block = b""
        if refs:
            pieces = [build_record(0xB1, struct.pack("<I", len(refs)))]
            for ref in refs:
                c1, r1, c2, r2 = parse_cell_range(ref)
                pieces.append(build_record(0xB0, struct.pack("<IIII", r1, r2, c1, c2)))
            pieces.append(build_record(0xB2))
            block = b"".join(pieces)
        if not block and not any(r.record_id in _MERGE_RECORDS for r, _ in records(data)):
            return
        self._apply_parts({path: replace_records(data, _MERGE_RECORDS, block, before=_AFTER_MERGES)})

    def set_hyperlinks(self, sheet_name: str, links: Mapping[str, Hyperlink | None]) -> None:
        """Set selected cells' hyperlinks; None removes one, other links are kept.

        Only the link changes: the cell's value and style stay as they are. A
        link whose range starts at a given cell is replaced as a whole. External
        targets reuse the sheet's hyperlink relationships, new ones get fresh
        ids, and a removed link's relationship goes unless another link uses it.
        """

        path, data = self._sheet_bin(sheet_name)
        changes = {}
        for ref, link in links.items():
            if link is not None and not isinstance(link, Hyperlink):
                raise TypeError("hyperlinks must be xlspy Hyperlink objects or None")
            changes[cell_ref(ref)] = link
        if not changes:
            return
        # (row, column, payload) of the links that stay, as they are in the file.
        kept: list[tuple[int, int, bytes]] = []
        dropped = set()
        used = set()
        had_links = False
        for record, payload in records(data):
            if record.record_id != 0x1EE:
                continue
            had_links = True
            if len(payload) < 16:
                raise InvalidFileError("XLSB hyperlink record is cut short")
            first_row, _, first_col, _ = struct.unpack_from("<4I", payload)
            relationship = read_wide(payload, 16)[0]
            if f"{column_label(first_col)}{first_row + 1}" in changes:
                dropped.add(relationship)
            else:
                used.add(relationship)
                kept.append((first_row, first_col, payload))
        entries = []
        for ref, link in changes.items():
            if link is not None:
                col, row, _, _ = parse_cell_range(ref)
                entries.append((row, col, link))
        if not entries and not dropped:
            return  # nothing to remove

        rels_name = rels_path(path)
        has_rels = self._package.has(rels_name)
        root = safe_fromstring(self._package.get(rels_name)) if has_rels else ET.Element(f"{{{PKG_REL}}}Relationships")
        by_target = {
            rel.get("Target"): rel.get("Id")
            for rel in root
            if rel.get("Type") == HYPERLINK_TYPE and rel.get("TargetMode") == "External"
        }
        taken = {rel.get("Id") for rel in root}
        rels_changed = False
        block = list(kept)
        number = 1  # Ids only get taken here, so the first free one never moves back.
        for row, col, link in entries:
            rid = None
            if not link.is_internal:
                rid = by_target.get(link.target)
                if rid is None:
                    while f"rId{number}" in taken:
                        number += 1
                    rid = f"rId{number}"
                    taken.add(rid)
                    ET.SubElement(
                        root,
                        f"{{{PKG_REL}}}Relationship",
                        {
                            "Id": rid,
                            "Type": HYPERLINK_TYPE,
                            "Target": link.target,
                            "TargetMode": "External",
                        },
                    )
                    by_target[link.target] = rid
                    rels_changed = True
                used.add(rid)
            block.append((row, col, _hlink_payload(row, col, link, rid)))
        for rel in list(root):
            if rel.get("Type") == HYPERLINK_TYPE and rel.get("Id") in dropped and rel.get("Id") not in used:
                root.remove(rel)
                rels_changed = True
        block.sort(key=lambda item: item[:2])
        records_block = b"".join(build_record(0x1EE, payload) for _, _, payload in block)
        parts = {path: replace_records(data, {0x1EE} if had_links else (), records_block, before=_BRT_AFTER_HYPERLINKS)}
        removed: list[str] = []
        if rels_changed and not len(root):
            if has_rels:
                removed.append(rels_name)
        elif rels_changed:
            ET.register_namespace("", PKG_REL)
            parts[rels_name] = b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + ET.tostring(
                root, encoding="utf-8", xml_declaration=False
            )
        self._apply_parts(parts, removed)

    def set_data_validations(self, sheet_name: str, rules: Sequence[DataValidation]) -> None:
        """Replace the sheet's data validation rules with ``rules``."""

        rules = list(rules)
        for rule in rules:
            if not isinstance(rule, DataValidation):
                raise TypeError("data validations must be xlspy DataValidation objects")
        path, data = self._sheet_bin(sheet_name)
        targets = {BRT_BEGIN_DVALS, BRT_DVAL, BRT_END_DVALS}
        if not rules and not any(r.record_id in targets for r, _ in records(data)):
            return
        original_workbook = self._package.get("xl/workbook.bin")
        context = self._context(original_workbook)
        block = validations_bin(rules, context)
        self._apply_parts(
            {
                path: replace_records(data, targets, block, before=(0x1EE,) + _BRT_AFTER_HYPERLINKS),
                "xl/workbook.bin": context.write_workbook(original_workbook),
            }
        )

    def set_conditional_formats(
        self,
        sheet_name: str,
        formats: Iterable[tuple[str, bool | None, list[Any]]],
        dxf_id: Callable[[Any], int],
        links: Mapping[int, bytes] | None = None,
    ) -> None:
        """Replace the sheet's conditional formats with ``formats``, an
        iterable of ``(sqref, pivot, rules)``; ``dxf_id(dxf)`` returns the
        index of a rule's differential style in the style sheet. ``links`` maps
        ``id(rule)`` to the ``BrtCFRuleExt`` payload of a rule whose Excel 2010
        extension is kept as it is in the file."""

        path, data = self._sheet_bin(sheet_name)
        original_workbook = self._package.get("xl/workbook.bin")
        context = self._context(original_workbook)
        block = conditional_formats_bin(formats, context, dxf_id, links)
        data, groups = without_conditional_formats(data, frozenset((links or {}).values()))
        if block:
            data = replace_records(data, (), block, before=(0x23D, 0x1EE) + _BRT_AFTER_HYPERLINKS)
        if groups:
            data = insert_extension(data, groups)
        self._apply_parts({path: data, "xl/workbook.bin": context.write_workbook(original_workbook)})

    def set_workbook_protection(self, protection: WorkbookProtection) -> None:
        """Set or replace the workbook protection."""
        if not isinstance(protection, WorkbookProtection):
            raise TypeError("protection must be WorkbookProtection")
        data = self._package.get("xl/workbook.bin")
        data = replace_records(
            data, {BOOK_PROTECTION, BOOK_PROTECTION_ISO}, workbook_protection_bin(protection), before=(0x87, 0x8F)
        )
        self._apply_parts({"xl/workbook.bin": data})

    def _invalidate_calculation(self, updates: dict[str, Any], removed: list[str]) -> None:
        updates["xl/workbook.bin"] = request_recalculation(
            updates.get("xl/workbook.bin", self._package.get("xl/workbook.bin"))
        )
        rp = "xl/_rels/workbook.bin.rels"
        rels = safe_fromstring(updates.get(rp, self._package.get(rp)))
        types = safe_fromstring(updates.get("[Content_Types].xml", self._package.get("[Content_Types].xml")))
        for node in list(rels):
            if node.get("Type") == REL + "/calcChain":
                part = resolve_part("xl/workbook.bin", node.attrib["Target"])
                removed.append(part)
                rels.remove(node)
                for ct in list(types):
                    if ct.get("PartName") == "/" + part:
                        types.remove(ct)
        updates[rp] = ET.tostring(rels, encoding="utf-8")
        updates["[Content_Types].xml"] = ET.tostring(types, encoding="utf-8")

    def _ensure_dynamic_metadata(self) -> None:
        """Ensure xl/metadata.bin and its content-type and relationship exist.

        The part is static: one entry serves every dynamic-array anchor.
        """
        updates: dict[str, Any] = {}
        removed: list[str] = []
        if "xl/metadata.bin" not in self._package.names():
            updates["xl/metadata.bin"] = METADATA_BIN
        types = safe_fromstring(self._package.get("[Content_Types].xml"))
        if not any(node.get("PartName") == "/xl/metadata.bin" for node in list(types)):
            override = ET.SubElement(types, f"{{{CT}}}Override")
            override.set("PartName", "/xl/metadata.bin")
            override.set("ContentType", "application/vnd.ms-excel.sheetMetadata")
            updates["[Content_Types].xml"] = ET.tostring(types, encoding="utf-8")
        rp = "xl/_rels/workbook.bin.rels"
        rels = safe_fromstring(self._package.get(rp))
        if not any("sheetMetadata" in (node.get("Type") or "") for node in list(rels)):
            taken = {node.get("Id") for node in rels}
            number = 1
            while f"rId{number}" in taken:
                number += 1
            node = ET.SubElement(rels, f"{{{PKG_REL}}}Relationship")
            node.set("Id", f"rId{number}")
            node.set("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata")
            node.set("Target", "metadata.bin")
            updates[rp] = ET.tostring(rels, encoding="utf-8")
        if updates:
            self._apply_parts(updates, removed)

    def update_cells(
        self, sheet_name: str, cells: Mapping[str, object], *, styles: Mapping[str, int] | None = None
    ) -> None:
        """Set cell values; ``styles`` maps addresses to cell XF indexes.

        An address only in ``styles`` keeps its value (or becomes a styled blank).
        """
        path, data = self._sheet_bin(sheet_name)
        values, style_ids, targets = self._normalize_cell_edits(
            cells,
            styles,
            cells_error="cells must map single-cell addresses to values",
            styles_error="styles must map single-cell addresses to XF indexes",
            duplicate_error="duplicate cell address {ref}",
            keep=KEEP,
        )
        if not targets:
            return
        begin_start, begin_end, end_start, row_starts, merges, groups, dimension, cell_bounds = _scan_sheet(data)
        check_merged_refs(data, [ref for ref, value in values.items() if value is not None], merges)
        for r1, r2, c1, c2 in groups:
            if any(c1 <= parse_cell_range(ref)[0] <= c2 and r1 <= parse_cell_range(ref)[1] <= r2 for ref in values):
                raise ValueError("editing members of array/shared/data-table formulas is unsupported")
        has_formulas = any(isinstance(value, (Formula, ArrayFormula, DataTableFormula)) for value in values.values())
        original_workbook = self._package.get("xl/workbook.bin") if has_formulas else None
        context = self._context(original_workbook) if has_formulas else None
        # Encode everything before staging any changes, including all formulas.
        for ref, value in values.items():
            col, row, _, _ = parse_cell_range(ref)
            encode_cell(value, col, 0, context, sheet_name, row, self._date_1904)
        patched, removed_shared_refs = self._rebuild_bin_rows(
            data,
            begin_end,
            end_start,
            row_starts,
            targets,
            style_ids,
            context,
            sheet_name,
        )
        patched = self._patch_bin_dimension(patched, dimension, begin_start, targets, cell_bounds)
        updates, removed = self._bin_update_parts(path, patched, context, original_workbook, removed_shared_refs)
        self._drop_bin_binary_index(updates, removed, path)
        self._apply_parts(updates, removed)
        self._account_removed_shared_strings(removed_shared_refs)
        if self._shared_strings_loaded and "xl/sharedStrings.bin" in updates:
            self._shared_strings_data = updates["xl/sharedStrings.bin"]

    def _rebuild_bin_rows(
        self,
        data: bytes,
        begin_end: int,
        end_start: int,
        row_starts: list[tuple[int, int]],
        targets: dict[str, Any],
        style_ids: dict[str, int],
        context: FormulaContext | None,
        sheet_name: str,
    ) -> tuple[bytes, int]:
        by_row: dict[Any, Any] = {}
        for ref, value in targets.items():
            col, row, _, _ = parse_cell_range(ref)
            by_row.setdefault(row, {})[col] = (value, style_ids.get(ref))
        output = [data[:begin_end]]
        cursor = begin_end
        removed_shared_refs = 0
        pending = sorted(by_row)
        next_pending = 0
        for index, (row_start, row) in enumerate(row_starts):
            row_end = row_starts[index + 1][0] if index + 1 < len(row_starts) else end_start
            output.append(data[cursor:row_start])
            while next_pending < len(pending) and pending[next_pending] < row:
                new_row = pending[next_pending]
                next_pending += 1
                if new_row in by_row:
                    output.append(new_row_bytes(new_row, by_row.pop(new_row), context, sheet_name, self._date_1904))
            if row in by_row:
                edited, count = patch_row(
                    data[row_start:row_end], by_row.pop(row), context, sheet_name, row, self._date_1904
                )
                output.append(edited)
                removed_shared_refs += count
            else:
                output.append(data[row_start:row_end])
            cursor = row_end
        output.append(data[cursor:end_start])
        for row in sorted(by_row):
            output.append(new_row_bytes(row, by_row[row], context, sheet_name, self._date_1904))
        output.append(data[end_start:])
        return b"".join(output), removed_shared_refs

    @staticmethod
    def _patch_bin_dimension(
        patched: bytes,
        dimension: Any,
        begin_start: int,
        targets: dict[str, Any],
        cell_bounds: Any,
    ) -> bytes:
        coordinates = [parse_cell_range(ref) for ref in targets]
        # Existing cells count too: xlspy before 0.11 wrote an A1:A1 placeholder.
        if cell_bounds is not None:
            coordinates.append(cell_bounds)
        if dimension is not None:
            r1, r2, c1, c2 = dimension[2]
            # (0, 0, 0, 0) is an empty sheet (or A1 alone, which the scan above
            # finds): keeping it would stretch a new sheet's range to A1.
            if (r1, r2, c1, c2) != (0, 0, 0, 0):
                coordinates.append((c1, r1, c2, r2))
        bounds = struct.pack(
            "<IIII",
            min(v[1] for v in coordinates),
            max(v[3] for v in coordinates),
            min(v[0] for v in coordinates),
            max(v[2] for v in coordinates),
        )
        if dimension is not None and dimension[1] <= begin_start:
            # Before the sheet data, so its offsets are unchanged in ``patched``.
            return patched[: dimension[0]] + build_record(0x94, bounds) + patched[dimension[1] :]
        return cast(bytes, replace_records(patched, {0x94}, build_record(0x94, bounds), before=(0x85, 0x91)))

    def _bin_update_parts(
        self,
        path: str,
        patched: bytes,
        context: FormulaContext | None,
        original_workbook: bytes | None,
        removed_shared_refs: int,
    ) -> tuple[dict[str, Any], list[str]]:
        updates: dict[str, Any] = {path: patched}
        removed: list[str] = []
        if context is not None and original_workbook is not None:
            updates["xl/workbook.bin"] = context.write_workbook(original_workbook)
        if removed_shared_refs and self._package.has("xl/sharedStrings.bin"):
            sst = self._package.get("xl/sharedStrings.bin")
            chunks = []
            for record, payload in records(sst):
                if record.record_id == 0x9F:
                    count, unique = struct.unpack("<II", payload)
                    chunks.append(build_record(0x9F, struct.pack("<II", max(0, count - removed_shared_refs), unique)))
                else:
                    chunks.append(sst[record.header_start : record.data_end])
            updates["xl/sharedStrings.bin"] = b"".join(chunks)
        self._invalidate_calculation(updates, removed)
        return updates, removed

    def _drop_bin_binary_index(self, updates: dict[str, Any], removed: list[str], path: str) -> None:
        # Binary indexes contain offsets into row data. Discard the affected
        # cache rather than leave stale offsets; Excel can regenerate it.
        rp, rels, _ = find_comment_parts(self._package.get, self._package.names(), path)
        types = safe_fromstring(updates["[Content_Types].xml"])
        index_removed = False
        for node in list(rels):
            if node.get("Type", "").endswith("/xlBinaryIndex"):
                part = resolve_part(path, node.attrib["Target"])
                removed.append(part)
                rels.remove(node)
                index_removed = True
                for ct in list(types):
                    if ct.get("PartName") == "/" + part:
                        types.remove(ct)
        if index_removed:
            updates[rp] = ET.tostring(rels, encoding="utf-8")
            updates["[Content_Types].xml"] = ET.tostring(types, encoding="utf-8")


def encode_cell(
    value: Any,
    column: int,
    style: int,
    context: FormulaContext | None,
    sheet: str | None,
    row: int,
    date_1904: bool = False,
) -> bytes:
    header = struct.pack("<II", column, style)
    if value is None:
        return build_record(1, header)
    if isinstance(value, ArrayFormula):
        # The openpyxl object is accepted here; a plain Formula(array_ref=...)
        # through update_cells stays refused (it is a scalar-edit API), as before.
        return formula_cell(
            Formula(value.text, array_ref=value.ref),
            column,
            style,
            context,
            sheet=sheet,
            row=row,
        )
    if isinstance(value, DataTableFormula):
        raise UnsupportedFeatureError("an XLSB workbook cannot store a data-table formula; write it to XLSX")
    if isinstance(value, Formula):
        if value.array_ref is not None:
            raise ValueError("update_cells supports scalar formulas only")
        if value.spill_ref is not None:
            raise UnsupportedFeatureError("update_cells cannot write dynamic-array formulas")
        encoded: bytes = formula_cell(value, column, style, context, sheet=sheet, row=row)
        return encoded
    if isinstance(value, bool):
        return build_record(4, header + bytes([value]))
    if isinstance(value, (datetime.date, datetime.datetime)):
        return build_record(5, header + struct.pack("<d", datetime_to_serial(value, date_1904)))
    if isinstance(value, (numbers.Real, Decimal)):
        if not math.isfinite(value):
            raise ValueError("numeric cell values must be finite")
        return build_record(5, header + struct.pack("<d", float(value)))
    if not isinstance(value, str):
        raise TypeError(f"unsupported cell value {type(value).__name__}")
    check_cell_text(value)
    return build_record(6, header + wide_string(value))


# A style-only edit: the cell keeps its record (and value), only its XF changes.
KEEP = object()
# One cell edit: the new value (or KEEP) and the new XF index (None: keep the current one).
CellEdit = tuple[Any, int | None]


def _encode_entry(
    entry: CellEdit,
    column: int,
    current_style: int,
    context: FormulaContext | None,
    sheet: str | None,
    row: int,
    date_1904: bool,
) -> bytes:
    """Encode a ``(value, style)`` edit of a cell that has no record to keep."""
    value, style = entry
    style = current_style if style is None else style
    return encode_cell(None if value is KEEP else value, column, style, context, sheet, row, date_1904)


def new_row_bytes(
    row: int, values: Mapping[int, CellEdit], context: FormulaContext | None, sheet: str | None, date_1904: bool = False
) -> bytes:
    payload = bytearray(25)
    struct.pack_into("<I", payload, 0, row)
    struct.pack_into("<I", payload, 8, 300)
    payload[13] = 1
    struct.pack_into("<II", payload, 17, min(values), max(values))
    return build_record(0, payload) + b"".join(
        _encode_entry(values[col], col, 0, context, sheet, row, date_1904) for col in sorted(values)
    )


def patch_row(
    data: bytes,
    values: Mapping[int, CellEdit],
    context: FormulaContext | None,
    sheet: str | None,
    row: int,
    date_1904: bool,
) -> tuple[bytes, int]:
    pending = dict(values)
    output = []
    removed_shared = 0
    previous_column = -1
    last_column = max(values)
    row_header = None
    for record, payload in records(data):
        kind = record.record_id
        if kind == 0:
            row_header = bytearray(payload)
            continue
        if 1 <= kind <= 0x12:
            if kind >= 0xC:
                column = previous_column + 1
                full_kind = kind - 0xB
                full_payload = struct.pack("<I", column) + payload
            else:
                column = struct.unpack_from("<I", payload)[0]
                full_kind, full_payload = kind, payload
            previous_column = column
            last_column = max(last_column, column)
            for new_column in sorted(col for col in pending if col < column):
                output.append(_encode_entry(pending.pop(new_column), new_column, 0, context, sheet, row, date_1904))
            if column in pending:
                value, style = pending.pop(column)
                current = struct.unpack_from("<I", full_payload, 4)[0]
                if value is KEEP:
                    # Keep the upper flag bits (fPhShow) of the style field.
                    new_payload = bytearray(full_payload)
                    struct.pack_into("<I", new_payload, 4, (current & 0xFF000000) | style)
                    output.append(build_record(full_kind, bytes(new_payload)))
                else:
                    output.append(
                        encode_cell(
                            value,
                            column,
                            current if style is None else (current & 0xFF000000) | style,
                            context,
                            sheet,
                            row,
                            date_1904,
                        )
                    )
                    removed_shared += full_kind == 7
            else:
                output.append(
                    build_record(full_kind, full_payload)
                    if kind >= 0xC
                    else data[record.header_start : record.data_end]
                )
        else:
            output.append(data[record.header_start : record.data_end])
    for column in sorted(pending):
        output.append(_encode_entry(pending[column], column, 0, context, sheet, row, date_1904))
    if row_header is None:
        raise ValueError("row header was not found")
    if len(row_header) >= 25:
        first_column = struct.unpack_from("<I", row_header, 17)[0]
        struct.pack_into("<II", row_header, 17, min(first_column, min(values)), last_column)
    return build_record(0, row_header) + b"".join(output), removed_shared
