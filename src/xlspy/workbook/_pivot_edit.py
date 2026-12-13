"""Edit and remove loaded XLSX pivot tables at save time.

The loader (``pivot_reader``) records where each pivot and its cache live.
A save compares each loaded pivot with the signature taken at load: a changed
aggregation, caption, name or style is patched into the pivot definition XML
as text (so the file's namespace declarations and extensions survive), the
definition and its cache are marked ``refreshOnLoad``, and — for the compact
layouts the writer itself renders — the report's value cells are recomputed
from the source table in the model, so no reader shows stale totals. A pivot
removed from ``ws.pivots`` loses its part, its sheet relationship and — when
no other pivot uses the cache — its cache definition, records and workbook
``pivotCaches`` entry. Edits a save cannot make exactly are refused before
any part changes.
"""

from __future__ import annotations

import re
from typing import Any
from xml.etree import ElementTree as ET

from .._metadata import PKG_REL, element_bytes as _bytes
from .._package_handle import PackageHandle
from ..exceptions import UnsupportedFeatureError
from ..pivots import (
    _NAME_RE,
    _SUBTOTALS,
    SUPPORTED_PIVOT_FUNCTIONS,
    PivotFeeder,
    PivotTable,
    PivotValue,
    normalize_pivots,
)
from ..refs import column_label, parse_cell_range
from ..styles import ExcelTable
from .._text import _attr
from ._drawings import _drop_part, _referenced
from ._objects import _Package, _rels_path, _resolve_part_target, remember_pivots

_ROOT_TAG = re.compile(r"<([\w.-]+:)?pivotTableDefinition\b[^>]*>", re.S)
_CACHE_TAG = re.compile(r"<([\w.-]+:)?pivotCacheDefinition\b[^>]*>", re.S)
_LOCATION_TAG = re.compile(r"<([\w.-]+:)?location\b[^>]*?(/?)>", re.S)
_STYLE_TAG = re.compile(r"<([\w.-]+:)?pivotTableStyleInfo\b[^>]*?(/?)>", re.S)
_DATA_FIELD_TAG = re.compile(r"<([\w.-]+:)?dataField\b[^>]*?(/?)>", re.S)
_PIVOT_CACHE_TAG = re.compile(r"<([\w.-]+:)?pivotCache\b[^>]*?(?:/>|>.*?</(?:[\w.-]+:)?pivotCache\s*>)", re.S)
_PIVOT_CACHES_BLOCK = re.compile(r"<([\w.-]+:)?pivotCaches\b[^>]*>(.*?)</(?:[\w.-]+:)?pivotCaches\s*>", re.S)
_WORKSHEET_SOURCE_TAG = re.compile(r"<([\w.-]+:)?worksheetSource\b[^>]*>", re.S)


def _pivot_contains(items: list[Any], item: Any) -> bool:
    return any(existing is item for existing in items)


def removed_pivots(sheet: Any) -> list[Any]:
    """The loaded pivots no longer on the sheet."""
    saved = getattr(sheet, "_saved_pivots", None) or []
    return [pivot for pivot in saved if not _pivot_contains(list(sheet._pivots), pivot)]


def _pivot_set_attr(tag: str, name: str, value: str | None) -> str:
    pattern = re.compile(rf"\s{name}\s*=\s*\"[^\"]*\"|\s{name}\s*=\s*'[^']*'")
    if value is None:
        return pattern.sub("", tag, count=1)
    replacement = f' {name}="{_attr(value)}"'
    if pattern.search(tag):
        return pattern.sub(replacement, tag, count=1)
    if tag.endswith("/>"):
        return tag[:-2].rstrip() + replacement + "/>"
    return tag[:-1].rstrip() + replacement + ">"


def _attr_value(tag: str, name: str) -> str | None:
    match = re.search(rf"\b{name}\s*=\s*\"([^\"]*)\"|\b{name}\s*=\s*'([^']*)'", tag)
    if match is None:
        return None
    return match.group(1) if match.group(1) is not None else match.group(2)


def _field_index(pivot: Any, field_name: str) -> int:
    names = pivot._field_names
    for index, name in enumerate(names):
        if name.casefold() == field_name.casefold():
            return index
    return -1


def check_pivot_edits(workbook: Any) -> None:
    """Refuse pivot edits a save cannot make exactly, before anything is written."""
    seen_names: set[str] = set()
    for sheet in workbook._sheets:
        for pivot in sheet._pivots:
            if pivot.name and pivot.name.casefold() in seen_names:
                raise ValueError(f"duplicate pivot table name {pivot.name!r}")
            if pivot.name:
                seen_names.add(pivot.name.casefold())
            if not pivot._is_edited():
                continue
            if not pivot.supports_edit:
                raise UnsupportedFeatureError(
                    f"pivot {pivot.name!r} cannot be edited: {pivot.unsupported_reason or 'not supported'}"
                )
            if _NAME_RE.fullmatch(pivot.name) is None:
                raise ValueError(
                    f"invalid pivot table name {pivot.name!r}; use letters, digits, "
                    "underscores and periods, starting with a letter or underscore"
                )
            if pivot.style is not None and (not isinstance(pivot.style, str) or not pivot.style):
                raise ValueError("pivot style must be a non-empty string or None")
            if not isinstance(pivot.autofit_columns, bool):
                raise TypeError("pivot autofit_columns must be a bool")
            saved_fields = pivot._saved_signature[4] if pivot._saved_signature else ()
            if len(pivot.data_fields) != len(saved_fields):
                raise UnsupportedFeatureError(
                    f"pivot {pivot.name!r}: adding or removing value fields of a loaded pivot is not supported yet"
                )
            if not pivot.data_fields:
                raise ValueError(f"pivot {pivot.name!r} needs at least one value field")
            for entry, _saved in zip(pivot.data_fields, saved_fields, strict=True):
                function = str(getattr(entry, "function", "")).casefold()
                if function not in SUPPORTED_PIVOT_FUNCTIONS:
                    raise ValueError(
                        f"pivot value function must be one of {sorted(SUPPORTED_PIVOT_FUNCTIONS)}, got {function!r}"
                    )
                field_name = getattr(entry, "field", None)
                if not isinstance(field_name, str) or not field_name:
                    raise ValueError("pivot value field must be a non-empty string")
                if pivot._field_names and _field_index(pivot, field_name) < 0:
                    raise ValueError(f"pivot field {field_name!r} is not a column of the pivot source")
                if getattr(entry, "name", None) is not None and (not isinstance(entry.name, str) or not entry.name):
                    raise ValueError("pivot value name must be a non-empty string or None")
                fmt = getattr(entry, "number_format", None)
                if fmt is not None and (not isinstance(fmt, str) or not fmt):
                    raise ValueError("pivot value number_format must be a non-empty string or None")


def _patch_definition(
    xml: str,
    pivot: Any,
    location: tuple[str, int, int] | None = None,
    num_fmt_ids: list[int | None] | None = None,
) -> str:
    root_match = _ROOT_TAG.search(xml)
    if root_match is None:
        raise ValueError(f"pivot part for {pivot.name!r} has no pivotTableDefinition")

    def patch_root(match: re.Match[str]) -> str:
        tag = match.group(0)
        tag = _pivot_set_attr(tag, "name", pivot.name)
        tag = _pivot_set_attr(tag, "useAutoFormatting", "1" if pivot.autofit_columns else "0")
        tag = _pivot_set_attr(tag, "dataCaption", pivot.data_caption)
        return _pivot_set_attr(tag, "refreshOnLoad", "1")

    xml = _ROOT_TAG.sub(patch_root, xml, count=1)
    prefix = root_match.group(1) or ""

    style_match = _STYLE_TAG.search(xml)
    if style_match is not None:
        xml = (
            xml[: style_match.start()]
            + _pivot_set_attr(style_match.group(0), "name", pivot.style)
            + xml[style_match.end() :]
        )
    elif pivot.style is not None:
        fragment = (
            f'<{prefix}pivotTableStyleInfo name="{_attr(pivot.style)}" showRowHeaders="1" '
            'showColHeaders="1" showRowStripes="0" showColStripes="0" showLastColumn="1"/>'
        )
        insert_at = xml.find(f"<{prefix}extLst")
        if insert_at < 0:
            insert_at = xml.rfind(f"</{prefix}pivotTableDefinition")
        if insert_at >= 0:
            xml = xml[:insert_at] + fragment + xml[insert_at:]

    entries = list(pivot.data_fields)

    def patch_data_field(match: re.Match[str]) -> str:
        index = patch_data_field.index  # type: ignore[attr-defined]
        patch_data_field.index = index + 1  # type: ignore[attr-defined]
        entry = entries[index]
        tag = match.group(0)
        tag = _pivot_set_attr(tag, "fld", str(_field_index(pivot, entry.field)))
        tag = _pivot_set_attr(tag, "name", entry.caption)
        function = str(entry.function).casefold()
        tag = _pivot_set_attr(tag, "subtotal", None if function == "sum" else _SUBTOTALS[function])
        if num_fmt_ids is not None:
            fmt_id = num_fmt_ids[index] if index < len(num_fmt_ids) else None
            tag = _pivot_set_attr(tag, "numFmtId", None if fmt_id is None else str(fmt_id))
        return tag

    patch_data_field.index = 0  # type: ignore[attr-defined]
    xml = _DATA_FIELD_TAG.sub(patch_data_field, xml)

    if location is not None:
        ref, first_header, first_data = location
        location_match = _LOCATION_TAG.search(xml)
        if location_match is not None:
            tag = location_match.group(0)
            tag = _pivot_set_attr(tag, "ref", ref)
            tag = _pivot_set_attr(tag, "firstHeaderRow", str(first_header))
            tag = _pivot_set_attr(tag, "firstDataRow", str(first_data))
            xml = xml[: location_match.start()] + tag + xml[location_match.end() :]
    return xml


def _patch_cache_refresh(xml: str) -> str:
    """Mark a pivot cache definition to refresh on load, as Excel writes it."""
    return _CACHE_TAG.sub(lambda match: _pivot_set_attr(match.group(0), "refreshOnLoad", "1"), xml, count=1)


def _remove_cache_entry(workbook_xml: str, cache_id: int) -> str:
    def keep_unused(match: re.Match[str]) -> str:
        return "" if _attr_value(match.group(0), "cacheId") == str(cache_id) else match.group(0)

    xml = _PIVOT_CACHE_TAG.sub(keep_unused, workbook_xml)

    def drop_empty(match: re.Match[str]) -> str:
        return "" if not match.group(2).strip() else match.group(0)

    return _PIVOT_CACHES_BLOCK.sub(drop_empty, xml)


def _remove_pivot_parts(package: _Package, pivots: list[Any], remaining_cache_ids: set[int]) -> None:
    """Drop the parts and relationships of ``pivots`` from the staged package."""
    ET.register_namespace("", PKG_REL)
    for pivot in pivots:
        part = pivot._part
        if part and pivot._sheet_part:
            rels = package.rels(pivot._sheet_part)
            changed = False
            for node in list(rels):
                target = node.get("Target")
                if target and _resolve_part_target(pivot._sheet_part, target) == part:
                    rels.remove(node)
                    changed = True
            if changed:
                package.set(_rels_path(pivot._sheet_part), _bytes(rels))
        if part:
            _drop_part(package, part)
        cache_part = pivot._cache_part
        if not cache_part or pivot.cache_id in remaining_cache_ids:
            continue
        workbook_xml = package.require("xl/workbook.xml").decode("utf-8")
        package.set("xl/workbook.xml", _remove_cache_entry(workbook_xml, pivot.cache_id).encode("utf-8"))
        workbook_rels = package.rels("xl/workbook.xml")
        changed = False
        for node in list(workbook_rels):
            target = node.get("Target")
            if (
                target
                and node.get("TargetMode") != "External"
                and _resolve_part_target("xl/workbook.xml", target) == cache_part
            ):
                workbook_rels.remove(node)
                changed = True
        if changed:
            package.set(_rels_path("xl/workbook.xml"), _bytes(workbook_rels))
        if _referenced(package, cache_part, set()):
            continue
        records_part = pivot._records_part
        _drop_part(package, cache_part)
        if records_part and not _referenced(package, records_part, set()):
            _drop_part(package, records_part)


def _source_table(workbook: Any, pivot: Any) -> tuple[Any, ExcelTable] | None:
    """The pivot's source sheet and table in the model, when both can be found."""
    if pivot.source_name:
        for sheet in workbook._sheets:
            for table in sheet.tables:
                names = {
                    str(getattr(table, attr)).casefold()
                    for attr in ("displayName", "name", "display_name")
                    if getattr(table, attr, None)
                }
                if pivot.source_name.casefold() in names and getattr(table, "ref", None):
                    columns = table.columns
                    excel_table = ExcelTable(
                        display_name=str(table.displayName or table.name),
                        ref=table.ref,
                        columns=tuple(columns) if columns and all(isinstance(c, str) for c in columns) else None,
                        header_row=table.header_row,
                        totals_row=table.totals_row,
                        style_name=table.style_name or "TableStyleMedium9",
                    )
                    return sheet, excel_table
        return None
    if pivot.source_sheet and pivot.source_ref:
        for sheet in workbook._sheets:
            if sheet.title.casefold() == pivot.source_sheet.casefold() or (
                sheet._original_title.casefold() == pivot.source_sheet.casefold()
            ):
                return sheet, ExcelTable(
                    display_name="PivotSource", ref=pivot.source_ref, header_row=True, totals_row=False
                )
    return None


def _rerender(workbook: Any, sheet: Any, pivot: Any) -> tuple[dict[str, Any], tuple[str, int, int] | None] | None:
    """Recompute an edited pivot's report cells from its source table in the model.

    Returns ``(cell updates, location patch)`` — the location patch only when
    the recomputed report has a different shape than the stored one — or None
    when the layout is not one the writer renders (several row fields, hidden
    items, an unresolvable source), in which case the definition edit stands
    alone and Excel rebuilds the report on its next pivot refresh.
    """
    if not pivot.supports_edit or pivot._has_hidden_items or pivot._part is None:
        return None
    if len(pivot.row_fields) != 1 or len(pivot.col_fields) > 1 or not pivot.data_fields:
        return None
    found = _source_table(workbook, pivot)
    if found is None:
        return None
    source_sheet, excel_table = found
    try:
        first_col, first_row, _last_col, _last_row = parse_cell_range(pivot.location)
        location_cell = f"{column_label(first_col)}{first_row + 1}"
        spec = PivotTable(
            source=excel_table.display_name,
            rows=pivot.row_fields[0],
            columns=pivot.col_fields[0] if pivot.col_fields else (),
            filters=pivot.page_fields,
            values=[
                PivotValue(
                    field=str(entry.field),
                    function=str(entry.function).casefold(),
                    name=getattr(entry, "name", None),
                    number_format=getattr(entry, "number_format", None),
                )
                for entry in pivot.data_fields
            ],
            location=location_cell,
            sheet=sheet.title,
            name=pivot.name or None,
            style=pivot.style or "PivotStyleLight16",
            data_caption=pivot.data_caption,
            autofit_columns=pivot.autofit_columns,
        )
        plans = normalize_pivots([spec], [excel_table], set(), sheet.title)
        feeder = PivotFeeder(plans[0])
        _c1, table_first_row, _c2, table_last_row = parse_cell_range(excel_table.ref)
        last_col = _c2
        for row_index in range(table_first_row, table_last_row + 1):
            row_values: list[Any] = []
            for column in range(last_col + 1):
                cell = source_sheet._existing_cell(row_index + 1, column + 1)
                row_values.append(cell.value if cell is not None else None)
            feeder.feed(row_index, row_values)
        render = feeder.result()
    except (ValueError, TypeError, KeyError, IndexError):
        return None

    cells: dict[tuple[int, int], Any] = {}
    for row, column, value in render.cells:
        cells[(row, column)] = value[0] if isinstance(value, tuple) else value
    captions = {str(entry.caption) for entry in pivot.data_fields} | {
        f"Total: {entry.caption}" for entry in pivot.data_fields
    }
    try:
        same_shape = parse_cell_range(render.ref) == parse_cell_range(pivot.location)
    except (ValueError, TypeError):
        return None
    # A merged pivot report cannot be rewritten cell by cell; leave it to Excel.
    merged = getattr(sheet, "_merged_cells", None)
    if merged is not None and any(
        parse_cell_range(str(rng)) for rng in merged.ranges if _ranges_overlap(str(rng), pivot.location)
    ):
        return None
    if same_shape:
        updates: dict[str, Any] = {}
        for (row, column), value in cells.items():
            if isinstance(value, (int, float)) and not isinstance(value, bool):
                updates[f"{column_label(column)}{row + 1}"] = value
            elif isinstance(value, str) and value in captions:
                updates[f"{column_label(column)}{row + 1}"] = value
        return updates, None
    updates = {f"{column_label(column)}{row + 1}": value for (row, column), value in cells.items()}
    old_c1, old_r1, old_c2, old_r2 = parse_cell_range(pivot.location)
    for row in range(old_r1, old_r2 + 1):
        for column in range(old_c1, old_c2 + 1):
            updates.setdefault(f"{column_label(column)}{row + 1}", None)
    # Cells the new report writes keep their values over the clearing Nones.
    for (row, column), value in cells.items():
        updates[f"{column_label(column)}{row + 1}"] = value
    return updates, (render.ref, render.first_header_row, render.first_data_row)


def _ranges_overlap(left: str, right: str) -> bool:
    try:
        l1, r1, l2, r2 = parse_cell_range(left)
        c1, t1, c2, t2 = parse_cell_range(right)
    except (ValueError, TypeError):
        return False
    return not (l2 < c1 or c2 < l1 or r2 < t1 or t2 < r1)


def _report_clears(pivot: Any) -> dict[str, Any]:
    """Cells of a removed pivot's report, page-field rows above included."""
    try:
        c1, r1, c2, r2 = parse_cell_range(pivot.location)
    except (ValueError, TypeError):
        return {}
    clears: dict[str, Any] = {}
    for row in range(max(0, r1 - len(pivot.page_fields)), r2 + 1):
        for column in range(c1, c2 + 1):
            clears[f"{column_label(column)}{row + 1}"] = None
    return clears


def _fmt_ids_for(workbook: Any, pivot: Any) -> list[int | None]:
    """The numFmtId of each data field, interning new formats in the style table."""
    styles = getattr(workbook, "_styles", None)
    ids: list[int | None] = []
    for entry in pivot.data_fields:
        fmt = getattr(entry, "number_format", None)
        if fmt is None:
            ids.append(None)
        elif styles is not None and hasattr(styles, "_intern_numfmt"):
            known = fmt in getattr(styles, "_numfmt_by_code", {})
            ids.append(int(styles._intern_numfmt(fmt)))
            if not known:
                workbook._styles_dirty = True
            if hasattr(entry, "_num_fmt_id"):
                entry._num_fmt_id = ids[-1]
        else:
            ids.append(getattr(entry, "_num_fmt_id", None))
    return ids


def _patch_edited_pivots(
    package: _Package,
    workbook: Any,
    edits: list[tuple[Any, Any]],
    rerenders: dict[int, tuple[dict[str, Any], tuple[str, int, int] | None]],
) -> None:
    for _sheet, pivot in edits:
        data = package.get(pivot._part)
        if data is None:
            continue
        location = rerenders.get(id(pivot), (None, None))[1]
        fmt_ids = _fmt_ids_for(workbook, pivot)
        package.set(pivot._part, _patch_definition(data.decode("utf-8"), pivot, location, fmt_ids).encode("utf-8"))
        if location is not None:
            pivot.location = location[0]
        if pivot._cache_part:
            cache_data = package.get(pivot._cache_part)
            if cache_data is not None:
                package.set(pivot._cache_part, _patch_cache_refresh(cache_data.decode("utf-8")).encode("utf-8"))


def save_pivot_edits(workbook: Any, updater: Any) -> None:
    """Apply pivot removals and edits to the staged package, when there are any."""
    removals: list[Any] = []
    removals_by_sheet: dict[str, dict[str, Any]] = {}
    for sheet in workbook._sheets:
        gone = removed_pivots(sheet)
        removals.extend(gone)
        for pivot in gone:
            removals_by_sheet.setdefault(sheet.title, {}).update(_report_clears(pivot))
    edits = [
        (sheet, pivot) for sheet in workbook._sheets for pivot in sheet._pivots if pivot._is_edited() and pivot._part
    ]
    if not removals and not edits:
        return
    rerenders: dict[int, tuple[dict[str, Any], tuple[str, int, int] | None]] = {}
    for sheet, pivot in edits:
        rendered = _rerender(workbook, sheet, pivot)
        if rendered is not None:
            rerenders[id(pivot)] = rendered
    package = _Package(updater)
    if removals:
        removed_ids = {id(pivot) for pivot in removals}
        remaining = {
            pivot.cache_id for sheet in workbook._sheets for pivot in sheet._pivots if id(pivot) not in removed_ids
        }
        _remove_pivot_parts(package, removals, remaining)
    _patch_edited_pivots(package, workbook, edits, rerenders)
    package.commit()
    styles = getattr(workbook, "_styles", None)
    if styles is not None and getattr(workbook, "_styles_dirty", False):
        PackageHandle(updater).package.set("xl/styles.xml", styles.to_bytes())
        workbook._styles_dirty = False
    for sheet_title, clears in removals_by_sheet.items():
        if clears:
            updater.update_cells(sheet_title, clears)
    # Recomputed report cells go through the updater one sheet at a time, so a
    # sheet is scanned once however many of its pivots changed.
    by_sheet: dict[str, dict[str, Any]] = {}
    for sheet, pivot in edits:
        rendered = rerenders.get(id(pivot))
        if rendered is not None and rendered[0]:
            by_sheet.setdefault(sheet.title, {}).update(rendered[0])
    for sheet_title, updates in by_sheet.items():
        updater.update_cells(sheet_title, updates)
    for sheet in workbook._sheets:
        for pivot in sheet._pivots:
            pivot._mark_saved()
        remember_pivots(sheet)


def drop_pivot_parts(updater: Any, pivots: list[Any], remaining_cache_ids: set[int]) -> None:
    """Remove ``pivots`` and their caches from the staged package and commit."""
    if not pivots:
        return
    package = _Package(updater)
    _remove_pivot_parts(package, pivots, remaining_cache_ids)
    package.commit()


def renamed_pivot_parts(package: Any, old: str, new: str) -> dict[str, bytes]:
    """Pivot cache definitions whose worksheet source names the renamed sheet."""
    updated: dict[str, bytes] = {}
    for name in package.names():
        if not re.fullmatch(r"xl/pivotCache/pivotCacheDefinition\d*\.xml", name):
            continue
        xml = package.get(name).decode("utf-8")

        def patch(match: re.Match[str]) -> str:
            if _attr_value(match.group(0), "sheet") == old:
                return _pivot_set_attr(match.group(0), "sheet", new)
            return match.group(0)

        patched = _WORKSHEET_SOURCE_TAG.sub(patch, xml)
        if patched != xml:
            updated[name] = patched.encode("utf-8")
    return updated
