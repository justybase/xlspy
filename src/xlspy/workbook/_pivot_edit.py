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

import datetime
import re
import struct
from decimal import Decimal
from typing import Any
from xml.etree import ElementTree as ET

from .._metadata import PKG_REL, element_bytes as _bytes
from .._package_handle import PackageHandle
from .._slicer_cleanup import prune_slicers, staged_adapter
from .._xlsb_metadata import records as _xlsb_records, wide_string as _wide
from .._xlsb_pivots import _XLSB_SUBTOTAL_CODES, _trailing_pair, pivot_layout_bin, pivot_location_payload
from ..biff_utils import build_record as _build
from ..exceptions import UnsupportedFeatureError
from ..pivots import (
    _BLANK,
    _NAME_RE,
    _SUBTOTALS,
    SUPPORTED_PIVOT_FUNCTIONS,
    LoadedPivotField,
    PivotFeeder,
    PivotTable,
    PivotValue,
    _Metric,
    _key,
    normalize_pivots,
    pivot_table_xml,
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


def _forget_removed_slicers(
    workbook: Any, pivot_names: set[str], cache_names: list[str], cache_parts: Any = ()
) -> None:
    """Drop removed pivots' slicers/timelines (and their cache defined names) from the model.

    A slicer whose cache also drives a surviving pivot stays in both the
    package and the model; only slicers whose cache was dropped go.
    """
    folded = {name.casefold() for name in pivot_names}
    gone_parts = set(cache_parts)
    gone_caches = {name.casefold() for name in cache_names}

    def _gone(item: Any) -> bool:
        if item.pivot_name.casefold() not in folded:
            return False
        part = getattr(item, "_cache_part", None)
        return part is None or part in gone_parts or item.cache_name.casefold() in gone_caches

    for sheet in workbook._sheets:
        if getattr(sheet, "_pivot_slicers", None):
            sheet._pivot_slicers[:] = [s for s in sheet._pivot_slicers if not _gone(s)]
        if getattr(sheet, "_timelines", None):
            sheet._timelines[:] = [t for t in sheet._timelines if not _gone(t)]
    for name in cache_names:
        try:
            workbook.defined_names.remove(name)
        except (KeyError, ValueError):
            pass


def _sheet_names(workbook: Any) -> list[str]:
    return [getattr(sheet, "_original_title", None) or sheet.title for sheet in workbook._sheets]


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
                # Regenerating the layout sections needs a full fresh render;
                # without one the definition would stop matching the cache.
                rendered = _rerender(workbook, sheet, pivot) if _feeder_eligible(pivot) else None
                if rendered is None or rendered[2] is None:
                    raise UnsupportedFeatureError(
                        f"pivot {pivot.name!r}: adding or removing value fields needs a compact "
                        "layout (one row field, at most one column field, no hidden items) "
                        "over a source table this workbook holds"
                    )
            if not pivot.data_fields:
                raise ValueError(f"pivot {pivot.name!r} needs at least one value field")
            for entry, _saved in zip(pivot.data_fields, saved_fields, strict=False):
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
        if index >= len(entries):
            return match.group(0)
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


def _norm_key(value: Any) -> tuple[Any, ...]:
    key = _key(value)
    if key is _BLANK:
        return ("blank",)
    if isinstance(key, bool):
        return ("bool", key)
    if isinstance(key, (int, float, Decimal)):
        return ("num", key)
    if isinstance(key, datetime.datetime):
        return ("date", key.date().isoformat() if key.time() == datetime.time.min else key.isoformat())
    if isinstance(key, datetime.date):
        return ("date", key.isoformat())
    return ("str", str(key).casefold())


def _shared_index_at(pivot: Any, field: int, position: int) -> int:
    """Shared-item index for a grid item position.

    ``rowItems``/``colItems`` index into the pivot field's item list (the
    display order), whose entries in turn name shared cache items; without an
    item list the position is the shared index itself.
    """
    entries = pivot._field_items.get(field, ())
    if 0 <= position < len(entries):
        return int(entries[position][0])
    return position


def _expand_grid_items(items: tuple) -> list[tuple[tuple[int, ...], str | None, int]]:
    """``rowItems``/``colItems`` with repeats resolved: ``(xs, t, data index)`` per entry.

    A normal item inherits its first ``r`` indexes from the previous entry; a
    ``default`` item is a subtotal over its prefix; a ``grand`` item totals over
    everything on its axis.
    """
    entries: list[tuple[tuple[int, ...], str | None, int]] = []
    previous: tuple[int, ...] = ()
    for xs, kind, data_index, repeat in items:
        if kind == "grand":
            full: tuple[int, ...] = ()
        elif kind == "default":
            full = xs
        else:
            full = previous[:repeat] + xs
        entries.append((full, kind, data_index))
        if kind != "grand":
            previous = full
    return entries


def _merge_metrics(metrics: list[_Metric]) -> _Metric:
    merged = _Metric()
    for metric in metrics:
        merged.records += metric.records
        merged.count += metric.count
        merged.count_num += metric.count_num
        merged.total += metric.total
        if metric.minimum is not None:
            merged.minimum = metric.minimum if merged.minimum is None else min(merged.minimum, metric.minimum)
        if metric.maximum is not None:
            merged.maximum = metric.maximum if merged.maximum is None else max(merged.maximum, metric.maximum)
    return merged


def _source_value(source_sheet: Any, row_index: int, column: int) -> Any:
    cell = source_sheet._existing_cell(row_index + 1, column + 1)
    return cell.value if cell is not None else None


def _surgical_selections(
    pivot: Any, shared: dict[int, tuple[Any, ...]], group_fields: list[int]
) -> tuple[dict[int, set[tuple[Any, ...]]], dict[int, set[tuple[Any, ...]]]]:
    """Page-field selections and hidden axis items, as normalized value sets."""
    page_selected: dict[int, set[tuple[Any, ...]]] = {}
    for field in pivot._page_field_indexes:
        if field < 0 or field not in shared:
            continue
        entries = pivot._field_items.get(field)
        if entries:
            page_selected[field] = {
                _norm_key(shared[field][i]) for i, is_hidden in entries if not is_hidden and i < len(shared[field])
            }
    hidden_norms: dict[int, set[tuple[Any, ...]]] = {}
    for field in group_fields:
        hidden_indexes = {i for i, is_hidden in pivot._field_items.get(field, ()) if is_hidden}
        if hidden_indexes:
            hidden_norms[field] = {
                _norm_key(shared[field][i]) for i in hidden_indexes if i < len(shared.get(field, ()))
            }
    return page_selected, hidden_norms


def _surgical_groups(
    pivot: Any,
    source_sheet: Any,
    excel_table: Any,
    group_fields: list[int],
    data_indexes: list[int],
    page_selected: dict[int, set[tuple[Any, ...]]],
    hidden_norms: dict[int, set[tuple[Any, ...]]],
) -> dict[tuple[Any, ...], list[_Metric]]:
    """Source rows grouped by their axis values, page-filtered, with per-field metrics."""
    table_c1, table_r1, _table_c2, table_r2 = parse_cell_range(excel_table.ref)
    groups: dict[tuple[Any, ...], list[_Metric]] = {}
    for row_index in range(table_r1 + 1, table_r2 + 1 - (1 if excel_table.totals_row else 0)):
        if any(
            _norm_key(_source_value(source_sheet, row_index, table_c1 + field)) not in selected
            for field, selected in page_selected.items()
        ):
            continue
        if any(
            _norm_key(_source_value(source_sheet, row_index, table_c1 + field)) in hidden
            for field, hidden in hidden_norms.items()
        ):
            continue
        key = tuple(_norm_key(_source_value(source_sheet, row_index, table_c1 + field)) for field in group_fields)
        metrics = groups.setdefault(key, [_Metric() for _ in pivot.data_fields])
        for position, fld in enumerate(data_indexes):
            metrics[position].add(_source_value(source_sheet, row_index, table_c1 + fld))
    return groups


def _grid_shape_covers(
    pivot: Any,
    groups: dict[tuple[Any, ...], list[_Metric]],
    row_axes: list[int],
    col_axes: list[int],
    row_entries: list[tuple[tuple[int, ...], str | None, int]],
    col_entries: list[tuple[tuple[int, ...], str | None, int]],
    shared: dict[int, tuple[Any, ...]],
    group_fields: list[int],
) -> bool:
    """Whether every grouped source value already has a row/column in the stored grid."""
    represented: dict[int, set[tuple[Any, ...]]] = {}
    for axes, entries in ((row_axes, row_entries), (col_axes, col_entries)):
        for position, field in enumerate(axes):
            if field < 0:
                continue
            seen = represented.setdefault(field, set())
            for xs, kind, _data in entries:
                shared_index = _shared_index_at(pivot, field, xs[position]) if position < len(xs) else -1
                if kind is None and 0 <= shared_index < len(shared.get(field, ())):
                    seen.add(_norm_key(shared[field][shared_index]))
    return all(
        key[position] in represented[field]
        for key in groups
        for position, field in enumerate(group_fields)
        if field in represented
    )


def _surgical_rerender(sheet: Any, pivot: Any, source_sheet: Any, excel_table: Any) -> dict[str, Any] | None:
    """Recompute an edited pivot's data cells from its stored row/column items.

    The rendered grid itself is the layout: each row/column item names the
    shared cache items it groups by (prefixes for subtotal rows, empty for
    grand totals), so any layout Excel produced can be refreshed without
    re-rendering labels. Returns cell updates, or None when the stored grid
    cannot be mapped (no items, shape mismatch, unknown source columns).
    """
    if not pivot._row_items or not pivot._col_items:
        return None
    try:
        loc_c1, loc_r1, loc_c2, loc_r2 = parse_cell_range(pivot.location)
    except (ValueError, TypeError):
        return None
    if loc_r2 - loc_r1 + 1 - pivot._loc_first_data_row != len(pivot._row_items):
        return None
    if loc_c2 - loc_c1 + 1 - pivot._loc_first_data_col != len(pivot._col_items):
        return None
    merged = getattr(sheet, "_merged_cells", None)
    if merged is not None and any(_ranges_overlap(str(rng), pivot.location) for rng in merged.ranges):
        return None
    row_axes = list(pivot._row_field_indexes)
    col_axes = list(pivot._col_field_indexes)
    if not row_axes and not col_axes:
        return None
    group_fields = [f for f in row_axes + col_axes if f >= 0]
    field_positions = {field: position for position, field in enumerate(group_fields)}
    data_indexes = [_field_index(pivot, str(entry.field)) for entry in pivot.data_fields]
    shared: dict[int, tuple[Any, ...]] = pivot._shared_items
    if any(index < 0 for index in data_indexes) or any(field not in shared for field in group_fields):
        return None
    page_selected, hidden_norms = _surgical_selections(pivot, shared, group_fields)
    groups = _surgical_groups(pivot, source_sheet, excel_table, group_fields, data_indexes, page_selected, hidden_norms)
    row_entries = _expand_grid_items(pivot._row_items)
    col_entries = _expand_grid_items(pivot._col_items)
    # New source values the stored grid never heard of change the report's
    # shape: leave those to the feeder (compact layouts) or to Excel.
    if not _grid_shape_covers(pivot, groups, row_axes, col_axes, row_entries, col_entries, shared, group_fields):
        return None
    updates: dict[str, Any] = {}
    for row_offset, (row_xs, _row_kind, row_data) in enumerate(row_entries):
        for col_offset, (col_xs, _col_kind, col_data) in enumerate(col_entries):
            data_position = row_data if pivot._data_on_rows else col_data if pivot._data_on_cols else 0
            if not 0 <= data_position < len(pivot.data_fields):
                return None
            want: dict[int, tuple[Any, ...]] = {}
            for axes, xs in ((row_axes, row_xs), (col_axes, col_xs)):
                for position, field in enumerate(axes):
                    if field < 0 or position >= len(xs):
                        continue
                    values = shared.get(field, ())
                    shared_index = _shared_index_at(pivot, field, xs[position])
                    if not 0 <= shared_index < len(values):
                        return None
                    want[field] = _norm_key(values[shared_index])
            matched = [
                metrics
                for key, metrics in groups.items()
                if all(key[field_positions[field]] == norm for field, norm in want.items())
            ]
            function = str(pivot.data_fields[data_position].function).casefold()
            value = _merge_metrics([m[data_position] for m in matched]).result(function) if matched else None
            row = loc_r1 + pivot._loc_first_data_row + row_offset
            column = loc_c1 + pivot._loc_first_data_col + col_offset
            updates[f"{column_label(column)}{row + 1}"] = value
    updates.update(_caption_updates(sheet, pivot, loc_c1, loc_r1, loc_c2, loc_r2))
    return updates


def _caption_updates(sheet: Any, pivot: Any, loc_c1: int, loc_r1: int, loc_c2: int, loc_r2: int) -> dict[str, Any]:
    """Caption cells keep the file's labels: replace only the old captions."""
    saved_fields = pivot._saved_signature[4] if pivot._saved_signature else ()
    caption_map: dict[str, str] = {}
    for entry, saved in zip(pivot.data_fields, saved_fields, strict=False):
        old_caption = LoadedPivotField(saved[0], saved[1], saved[2]).caption
        new_caption = str(entry.caption)
        if old_caption != new_caption:
            caption_map[old_caption] = new_caption
            caption_map[f"Total: {old_caption}"] = f"Total: {new_caption}"
    updates: dict[str, Any] = {}
    for row in range(loc_r1, loc_r2 + 1):
        for column in range(loc_c1, loc_c2 + 1):
            cell = sheet._existing_cell(row + 1, column + 1)
            if cell is not None and isinstance(cell.value, str) and cell.value in caption_map:
                updates[f"{column_label(column)}{row + 1}"] = caption_map[cell.value]
    return updates


def _feeder_eligible(pivot: Any) -> bool:
    """Whether the writer's feeder can re-render this pivot exactly.

    The feeder aggregates every source row, so hidden items and page-field
    selections (which it does not know) disqualify it, as do layouts beyond
    one row field and one column field.
    """
    if pivot._has_hidden_items:
        return False
    if len(pivot.row_fields) != 1 or len(pivot.col_fields) > 1 or not pivot.data_fields:
        return False
    return not any(
        is_hidden for field in pivot._page_field_indexes for _index, is_hidden in pivot._field_items.get(field, ())
    )


def _rerender(workbook: Any, sheet: Any, pivot: Any) -> tuple[dict[str, Any], tuple[str, int, int] | None, Any] | None:
    """Recompute an edited pivot's report cells from its source table in the model.

    Returns ``(cell updates, location patch)`` — the location patch only when
    the recomputed report has a different shape than the stored one — or None
    when the layout is not one the writer renders (several row fields, hidden
    items, an unresolvable source), in which case the definition edit stands
    alone and Excel rebuilds the report on its next pivot refresh.
    """
    if not pivot.supports_edit or pivot._part is None:
        return None
    found = _source_table(workbook, pivot)
    if found is None:
        return None
    source_sheet, excel_table = found
    saved_count = len(pivot._saved_signature[4]) if pivot._saved_signature else len(pivot.data_fields)
    if len(pivot.data_fields) == saved_count:
        surgical = _surgical_rerender(sheet, pivot, source_sheet, excel_table)
        if surgical is not None:
            return surgical, None, None
    if not _feeder_eligible(pivot):
        return None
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
        return updates, None, render
    updates = {f"{column_label(column)}{row + 1}": value for (row, column), value in cells.items()}
    old_c1, old_r1, old_c2, old_r2 = parse_cell_range(pivot.location)
    for row in range(old_r1, old_r2 + 1):
        for column in range(old_c1, old_c2 + 1):
            updates.setdefault(f"{column_label(column)}{row + 1}", None)
    # Cells the new report writes keep their values over the clearing Nones.
    for (row, column), value in cells.items():
        updates[f"{column_label(column)}{row + 1}"] = value
    return updates, (render.ref, render.first_header_row, render.first_data_row), render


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


def _section_span(xml: str, tag: str) -> re.Match[str] | None:
    return re.search(rf"<([\w.-]+:)?{tag}\b[^>]*?(?:/>|>.*?</(?:[\w.-]+:)?{tag}\s*>)", xml, re.S)


def _regenerate_sections(xml: str, render: Any, fmt_ids: list[int | None]) -> str:
    """Replace the layout sections of a pivot definition with freshly rendered ones.

    Used when value fields were added or removed: the root attributes, style
    element and extensions of the file's own definition stay untouched, only
    the field/item sections follow the new layout (as the writer emits them).
    """
    generated = pivot_table_xml(render, fmt_ids)
    for tag in (
        "location",
        "pivotFields",
        "rowFields",
        "rowItems",
        "colFields",
        "colItems",
        "pageFields",
        "dataFields",
    ):
        gen = _section_span(generated, tag)
        orig = _section_span(xml, tag)
        if gen is None:
            if orig is not None:
                xml = xml[: orig.start()] + xml[orig.end() :]
            continue
        if orig is not None:
            xml = xml[: orig.start()] + gen.group(0) + xml[orig.end() :]
        else:
            anchor = _section_span(xml, "pivotTableStyleInfo") or _section_span(xml, "extLst")
            insert_at = anchor.start() if anchor else xml.rfind("</")
            xml = xml[:insert_at] + gen.group(0) + xml[insert_at:]
    return xml


def _patch_edited_pivots(
    package: _Package,
    workbook: Any,
    edits: list[tuple[Any, Any]],
    rerenders: dict[int, tuple[dict[str, Any], tuple[str, int, int] | None, Any]],
) -> None:
    for _sheet, pivot in edits:
        data = package.get(pivot._part)
        if data is None:
            continue
        rendered = rerenders.get(id(pivot))
        location = rendered[1] if rendered else None
        fmt_ids = _fmt_ids_for(workbook, pivot)
        xml = data.decode("utf-8")
        saved_count = len(pivot._saved_signature[4]) if pivot._saved_signature else len(pivot.data_fields)
        if rendered is not None and rendered[2] is not None and len(pivot.data_fields) != saved_count:
            xml = _regenerate_sections(xml, rendered[2], fmt_ids)
        package.set(pivot._part, _patch_definition(xml, pivot, location, fmt_ids).encode("utf-8"))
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
    rerenders: dict[int, tuple[dict[str, Any], tuple[str, int, int] | None, Any]] = {}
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
        # Slicers and timelines driven by a removed pivot go with it.
        pruned = prune_slicers(
            staged_adapter(package, _sheet_names(workbook)),
            pivot_names=[pivot.name for pivot in removals],
        )
        _forget_removed_slicers(workbook, {pivot.name for pivot in removals}, pruned.cache_names, pruned.removed_parts)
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


def _rewrite_xlsb_pivot_cache_ids(data: bytes, remaining: list[tuple[int, str]]) -> bytes:
    """Rebuild workbook.bin's pivot cache id list (``BrtBeginPivotCacheIDs``) for the remaining caches."""
    found = list(_xlsb_records(data))
    begin = next((i for i, (record, _payload) in enumerate(found) if record.record_id == 0x180), None)
    if begin is None:
        return data
    end = next(i for i in range(begin, len(found)) if found[i][0].record_id == 0x181)
    start = found[begin][0].header_start
    stop = found[end][0].data_end
    if not remaining:
        return data[:start] + data[stop:]
    body = b"".join(
        _build(0x182, struct.pack("<I", cache_id) + _wide(rel_id)) + _build(0x183)
        for cache_id, rel_id in sorted(remaining)
    )
    block = _build(0x180) + body + _build(0x181)
    return data[:start] + block + data[stop:]


def _drop_xlsb_pivot(package: Any, pivot: Any, remaining_caches: dict[int, str]) -> None:
    """Drop one XLSB pivot's part, sheet relationship and (unshared) cache."""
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
    if not cache_part or pivot.cache_id in remaining_caches:
        return
    rels = package.rels("xl/workbook.bin")
    changed = False
    for node in list(rels):
        target = node.get("Target")
        if (
            target
            and node.get("TargetMode") != "External"
            and _resolve_part_target("xl/workbook.bin", target) == cache_part
        ):
            rels.remove(node)
            changed = True
    if changed:
        package.set(_rels_path("xl/workbook.bin"), _bytes(rels))
    if _referenced(package, cache_part, set()):
        return
    _drop_part(package, cache_part)
    records_part = pivot._records_part
    if records_part and not _referenced(package, records_part, set()):
        _drop_part(package, records_part)


def remove_loaded_xlsb_pivots(workbook: Any, updater: Any) -> dict[str, dict[str, Any]]:
    """Delete XLSB pivots removed from the model; returns report clears by sheet title.

    Their tables, caches (unless shared), sheet relationships and workbook
    cache-id entries go with them. Reports are cleared by the caller after
    the sheets themselves are saved.
    """
    removals: list[tuple[Any, Any]] = []
    for sheet in workbook._sheets:
        for pivot in removed_pivots(sheet):
            removals.append((sheet, pivot))
    if not removals:
        return {}
    removed_ids = {id(pivot) for _sheet, pivot in removals}
    remaining_caches: dict[int, str] = {}
    for sheet in workbook._sheets:
        for pivot in sheet._pivots:
            if id(pivot) not in removed_ids and pivot._cache_part:
                remaining_caches[pivot.cache_id] = pivot._cache_part
    package = _Package(updater)
    ET.register_namespace("", PKG_REL)
    # Relationship ids of the surviving caches, read before any rel is dropped.
    rel_by_target: dict[str, str] = {}
    for node in package.rels("xl/workbook.bin"):
        target = node.get("Target")
        if target and node.get("TargetMode") != "External":
            rel_by_target[_resolve_part_target("xl/workbook.bin", target)] = node.get("Id") or ""
    # Slicers and timelines driven by a removed pivot go with it.
    pruned = prune_slicers(
        staged_adapter(package, _sheet_names(workbook)),
        pivot_names=[pivot.name for _sheet, pivot in removals],
    )
    _forget_removed_slicers(
        workbook, {pivot.name for _sheet, pivot in removals}, pruned.cache_names, pruned.removed_parts
    )
    for _sheet, pivot in removals:
        _drop_xlsb_pivot(package, pivot, remaining_caches)
    remaining_pairs = [
        (cache_id, rel_by_target[part]) for cache_id, part in remaining_caches.items() if part in rel_by_target
    ]
    package.set("xl/workbook.bin", _rewrite_xlsb_pivot_cache_ids(package.require("xl/workbook.bin"), remaining_pairs))
    package.commit()
    clears_by_sheet: dict[str, dict[str, Any]] = {}
    for sheet, pivot in removals:
        clears_by_sheet.setdefault(sheet.title, {}).update(_report_clears(pivot))
    for sheet in workbook._sheets:
        remember_pivots(sheet)
    return clears_by_sheet


def _record_span(data: bytes, begin_id: int, end_id: int, what: str) -> tuple[int, int]:
    """The byte span of the single ``begin_id``...``end_id`` block in a binary part."""
    records = list(_xlsb_records(data))
    begins = [index for index, (record, _payload) in enumerate(records) if record.record_id == begin_id]
    if len(begins) != 1:
        raise UnsupportedFeatureError(f"cannot regenerate the {what} of an XLSB pivot part with {len(begins)} blocks")
    begin = begins[0]
    end = next(
        (index for index in range(begin, len(records)) if records[index][0].record_id == end_id),
        None,
    )
    if end is None:
        raise UnsupportedFeatureError(f"cannot regenerate the {what} of an XLSB pivot part: block is unterminated")
    return records[begin][0].header_start, records[end][0].data_end


def _regenerate_xlsb_layout(data: bytes, render: Any, fmt_ids: list[int | None]) -> bytes:
    """Replace an XLSB pivot's location and field/item sections with a fresh render's.

    Used when value fields were added or removed: the view header, style and
    extension records stay untouched, only BrtBeginSXLocation and the
    BrtBeginSXVD...BrtEndSXDIS span follow the new layout (as the writer emits
    them), mirroring ``_regenerate_sections`` for XLSX.
    """
    loc_start, loc_end = _record_span(data, 0x13A, 0x139, "location")
    layout_start, layout_end = _record_span(data, 0x11F, 0x128, "field sections")
    if loc_end > layout_start:
        raise UnsupportedFeatureError("cannot regenerate the field sections of an XLSB pivot part out of order")
    location = _build(0x13A, pivot_location_payload(render)) + _build(0x139)
    return (
        data[:loc_start] + location + data[loc_end:layout_start] + pivot_layout_bin(render, fmt_ids) + data[layout_end:]
    )


def _patch_xlsb_location(data: bytes, render: Any) -> bytes:
    """Replace only the BrtBeginSXLocation payload, as XLSX patches the location element."""
    start, end = _record_span(data, 0x13A, 0x139, "location")
    return data[:start] + _build(0x13A, pivot_location_payload(render)) + _build(0x139) + data[end:]


def _patch_xlsb_pivot_table(
    data: bytes,
    pivot: Any,
    fmt_ids: list[int | None],
    layout_render: Any = None,
    location_render: Any = None,
) -> bytes:
    """Rewrite the SXView, SXDI and style records of an edited XLSB pivot part."""
    if layout_render is not None:
        data = _regenerate_xlsb_layout(data, layout_render, fmt_ids)
    elif location_render is not None:
        data = _patch_xlsb_location(data, location_render)
    out: list[bytes] = []
    last = 0
    di_index = 0
    for record, payload in _xlsb_records(data):
        replacement: bytes | None = None
        if record.record_id == 0x118:
            pair = _trailing_pair(payload)
            if pair is not None and pair[0] >= 4:
                prefix = bytearray(payload[: pair[0] - 4])
                cache_id = struct.unpack_from("<I", payload, pair[0] - 4)[0]
                if len(prefix) > 5:
                    if pivot.autofit_columns:
                        prefix[5] |= 0x01
                    else:
                        prefix[5] &= ~0x01
                replacement = (
                    bytes(prefix) + struct.pack("<I", cache_id) + _wide(pivot.name) + _wide(pivot.data_caption)
                )
        elif record.record_id == 0x125:
            if di_index < len(pivot.data_fields):
                entry = pivot.data_fields[di_index]
                function = str(entry.function).casefold()
                replacement = (
                    struct.pack(
                        "<6I",
                        _field_index(pivot, str(entry.field)),
                        _XLSB_SUBTOTAL_CODES[function],
                        0,
                        0,
                        0,
                        fmt_ids[di_index] or 0,
                    )
                    + b"\x01"
                    + _wide(str(entry.caption))
                )
            di_index += 1
        elif record.record_id == 0x201 and len(payload) >= 2:
            replacement = payload[:2] + (_wide(pivot.style) if pivot.style else struct.pack("<i", -1))
        if replacement is not None:
            out.append(data[last : record.header_start])
            out.append(_build(record.record_id, replacement))
            last = record.data_end
    out.append(data[last:])
    return b"".join(out)


def save_pivot_edits_xlsb(workbook: Any, updater: Any) -> None:
    """Patch edited XLSB pivot definitions and refresh their report cells."""
    edits = [
        (sheet, pivot) for sheet in workbook._sheets for pivot in sheet._pivots if pivot._is_edited() and pivot._part
    ]
    if not edits:
        return
    rerenders: dict[int, tuple[dict[str, Any], tuple[str, int, int] | None, Any]] = {}
    for sheet, pivot in edits:
        rendered = _rerender(workbook, sheet, pivot)
        if rendered is not None:
            rerenders[id(pivot)] = rendered
    package = _Package(updater)
    for _sheet, pivot in edits:
        data = package.get(pivot._part)
        if data is None:
            continue
        rendered = rerenders.get(id(pivot))
        saved_count = len(pivot._saved_signature[4]) if pivot._saved_signature else len(pivot.data_fields)
        layout_render = rendered[2] if rendered and len(pivot.data_fields) != saved_count else None
        if len(pivot.data_fields) != saved_count and layout_render is None:
            # check_pivot_edits refuses this before anything is written; refuse
            # here too so a staged package is never committed half-patched.
            raise UnsupportedFeatureError(
                f"pivot {pivot.name!r}: adding or removing value fields needs a compact layout "
                "over a source table this workbook holds"
            )
        location_render = rendered[2] if rendered and rendered[1] is not None and layout_render is None else None
        fmt_ids = _fmt_ids_for(workbook, pivot)
        package.set(pivot._part, _patch_xlsb_pivot_table(data, pivot, fmt_ids, layout_render, location_render))
        if rendered is not None and rendered[1] is not None:
            pivot.location = rendered[1][0]
    package.commit()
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
