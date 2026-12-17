"""Read pivot table definitions from a loaded XLSX package into the model.

A pivot lives in ``xl/pivotTables/pivotTableN.xml``, related from the
worksheet; its cache definition (and usually its cache records) hang off the
pivot's own relationships. This reader only interprets those parts: the
rendered pivot cells stay ordinary cells, and Excel rebuilds them when the
file opens with ``refreshOnLoad``.
"""

from __future__ import annotations

import datetime
import struct
from typing import Any, cast

from ._metadata import local_name as _local
from ._safe_xml import fromstring as safe_fromstring
from ._xlsb_metadata import read_wide, records
from ._xlsb_pivots import decode_pivot_cache_details, decode_pivot_table
from .comments import rels_path, resolve_part
from .pivots import SUPPORTED_PIVOT_FUNCTIONS, _SUBTOTAL_FUNCTIONS, LoadedPivotField, LoadedPivotTable
from .slicers import LoadedPivotSlicer, LoadedTimeline
from .styles.numbers import BUILTIN_FORMATS


def _children(node: Any, name: str) -> list[Any]:
    return [child for child in node if _local(child.tag) == name]


def _child(node: Any, name: str) -> Any | None:
    for child in node:
        if _local(child.tag) == name:
            return child
    return None


def _relationships(package: Any, part: str) -> list[tuple[str, str, str]]:
    """The relationships of ``part`` as ``(resolved target, type, r:id)`` rows."""
    path = rels_path(part)
    result: list[tuple[str, str, str]] = []
    if not package.has(path):
        return result
    root = safe_fromstring(package.get(path))
    for node in root:
        target = node.get("Target")
        if not target or node.get("TargetMode") == "External":
            continue
        result.append((resolve_part(part, target), node.get("Type", ""), node.get("Id", "")))
    return result


def _rel_target(package: Any, part: str, tail: str) -> str | None:
    for target, kind, _rid in _relationships(package, part):
        if kind.rsplit("/", 1)[-1] == tail:
            return target
    return None


def _custom_formats(package: Any) -> dict[int, str]:
    if not package.has("xl/styles.xml"):
        return {}
    try:
        root = safe_fromstring(package.get("xl/styles.xml"))
    except Exception:
        return {}
    formats: dict[int, str] = {}
    for container in root.iter():
        if _local(container.tag) != "numFmts":
            continue
        for node in container:
            raw_id = node.get("numFmtId")
            code = node.get("formatCode")
            if raw_id is not None and code is not None:
                try:
                    formats[int(raw_id)] = code
                except ValueError:
                    continue
    return formats


def _int_or_none(raw: str | None) -> int | None:
    if raw is None:
        return None
    try:
        return int(raw)
    except ValueError:
        return None


def _shared_value(node: Any) -> Any:
    tag = _local(node.tag)
    raw = node.get("v")
    if tag == "m" or raw is None:
        return None
    if tag == "b":
        return raw == "1"
    if tag == "n":
        try:
            number = float(raw)
        except ValueError:
            return raw
        return int(number) if number.is_integer() and abs(number) < 2**53 else number
    if tag == "d":
        try:
            return datetime.datetime.fromisoformat(raw)
        except ValueError:
            return raw
    return raw


def _cache_details(
    package: Any, cache_part: str | None
) -> tuple[list[str], str | None, str | None, str | None, str | None, list[str], dict[int, tuple[Any, ...]]]:
    """Field names, source triple, records part, refusal reasons and shared items from a cache."""
    if not cache_part or not package.has(cache_part):
        return [], None, None, None, None, [], {}
    root = safe_fromstring(package.get(cache_part))
    reasons: list[str] = []
    field_names: list[str] = []
    shared_items: dict[int, tuple[Any, ...]] = {}
    cache_fields = _child(root, "cacheFields")
    if cache_fields is not None:
        for field_index, cache_field in enumerate(_children(cache_fields, "cacheField")):
            field_names.append(cache_field.get("name") or "")
            if cache_field.get("formula"):
                reasons.append("calculated cache fields are not editable")
            if _child(cache_field, "fieldGroup") is not None:
                reasons.append("grouped cache fields are not editable")
            shared = _child(cache_field, "sharedItems")
            if shared is not None:
                shared_items[field_index] = tuple(_shared_value(node) for node in shared)
    source = _child(root, "cacheSource")
    worksheet_source = _child(source, "worksheetSource") if source is not None else None
    records_part = _rel_target(package, cache_part, "pivotCacheRecords")
    if worksheet_source is None:
        return field_names, None, None, None, records_part, reasons, shared_items
    return (
        field_names,
        worksheet_source.get("name"),
        worksheet_source.get("sheet"),
        worksheet_source.get("ref"),
        records_part,
        reasons,
        shared_items,
    )


def _axis(root: Any, field_names: list[str], container_name: str, item_name: str, attr: str) -> tuple[str, ...]:
    container = _child(root, container_name)
    if container is None:
        return ()
    names = []
    for item in _children(container, item_name):
        index = _int_or_none(item.get(attr))
        if index is None or index < 0:
            continue
        names.append(field_names[index] if index < len(field_names) else str(index))
    return tuple(names)


def _pivot_field_flags(root: Any, reasons: list[str]) -> tuple[bool, dict[int, tuple[tuple[int, bool], ...]]]:
    """Whether any pivot field hides items, its visible items, and grouping refusals."""
    pivot_fields = _child(root, "pivotFields")
    if pivot_fields is None:
        return False, {}
    hidden = False
    field_items: dict[int, tuple[tuple[int, bool], ...]] = {}
    for field_index, pivot_field in enumerate(_children(pivot_fields, "pivotField")):
        if _child(pivot_field, "fieldGroup") is not None:
            reasons.append("grouped pivot fields are not editable")
        items = _child(pivot_field, "items")
        if items is None:
            continue
        entries = []
        for item in _children(items, "item"):
            if item.get("t") is not None:
                continue
            index = _int_or_none(item.get("x"))
            if index is None:
                continue
            is_hidden = item.get("h") == "1"
            hidden = hidden or is_hidden
            entries.append((index, is_hidden))
        if entries:
            field_items[field_index] = tuple(entries)
    return hidden, field_items


def _axis_indexes(root: Any, container_name: str, item_name: str, attr: str) -> tuple[int, ...]:
    container = _child(root, container_name)
    if container is None:
        return ()
    indexes = []
    for item in _children(container, item_name):
        index = _int_or_none(item.get(attr))
        if index is not None:
            indexes.append(index)
    return tuple(indexes)


def _grid_items(root: Any, container_name: str) -> tuple[tuple[tuple[int, ...], str | None, int, int], ...]:
    """``rowItems``/``colItems`` as ``(xs, t, data index, repeat)`` per entry."""
    container = _child(root, container_name)
    if container is None:
        return ()
    items = []
    for entry in _children(container, "i"):
        xs = tuple(_int_or_none(node.get("v")) or 0 for node in _children(entry, "x"))
        items.append((xs, entry.get("t"), _int_or_none(entry.get("i")) or 0, _int_or_none(entry.get("r")) or 0))
    return tuple(items)


def _data_fields(
    root: Any, field_names: list[str], formats: dict[int, str], reasons: list[str]
) -> list[LoadedPivotField]:
    container = _child(root, "dataFields")
    if container is None:
        return []
    fields: list[LoadedPivotField] = []
    for data_field in _children(container, "dataField"):
        fld = _int_or_none(data_field.get("fld"))
        fld = -1 if fld is None else fld
        subtotal = (data_field.get("subtotal") or "sum").casefold()
        function = _SUBTOTAL_FUNCTIONS.get(subtotal, subtotal)
        if fld < 0:
            reasons.append("a data field without a source column is not editable")
        if data_field.get("baseField") not in (None, "0") or data_field.get("baseItem") not in (None, "0"):
            reasons.append("'show values as' calculations are not editable")
        if function not in SUPPORTED_PIVOT_FUNCTIONS:
            reasons.append(f"the {function!r} aggregation is not editable")
        fmt_id = _int_or_none(data_field.get("numFmtId"))
        number_format = (formats.get(fmt_id) or BUILTIN_FORMATS.get(fmt_id)) if fmt_id else None
        fields.append(
            LoadedPivotField(
                field=field_names[fld] if 0 <= fld < len(field_names) else str(fld),
                function=function,
                name=data_field.get("name"),
                number_format=number_format,
                _num_fmt_id=fmt_id,
            )
        )
    return fields


def read_pivot(package: Any, part: str, sheet_path: str, formats: dict[int, str]) -> LoadedPivotTable | None:
    """Parse one ``pivotTableN.xml`` part, or None when it is not a pivot definition."""
    root = safe_fromstring(package.get(part))
    if _local(root.tag) != "pivotTableDefinition":
        return None
    cache_part = _rel_target(package, part, "pivotCacheDefinition")
    field_names, source_name, source_sheet, source_ref, records_part, reasons, shared_items = _cache_details(
        package, cache_part
    )
    hidden, field_items = _pivot_field_flags(root, reasons)
    data_fields = _data_fields(root, field_names, formats, reasons)
    location_node = _child(root, "location")
    style_node = _child(root, "pivotTableStyleInfo")
    row_indexes = _axis_indexes(root, "rowFields", "field", "x")
    col_indexes = _axis_indexes(root, "colFields", "field", "x")
    page_indexes = _axis_indexes(root, "pageFields", "pageField", "fld")
    return LoadedPivotTable(
        name=root.get("name") or "",
        cache_id=_int_or_none(root.get("cacheId")) or 0,
        location=location_node.get("ref", "") if location_node is not None else "",
        row_fields=_axis(root, field_names, "rowFields", "field", "x"),
        col_fields=_axis(root, field_names, "colFields", "field", "x"),
        page_fields=_axis(root, field_names, "pageFields", "pageField", "fld"),
        data_fields=data_fields,
        style=style_node.get("name") if style_node is not None else None,
        autofit_columns=root.get("useAutoFormatting") == "1",
        data_caption=root.get("dataCaption") or "Values",
        source_name=source_name,
        source_sheet=source_sheet,
        source_ref=source_ref,
        _part=part,
        _cache_part=cache_part,
        _records_part=records_part,
        _sheet_part=sheet_path,
        _supports_edit=not reasons,
        _unsupported_reason="; ".join(dict.fromkeys(reasons)) or None,
        _has_hidden_items=hidden,
        _row_field_indexes=row_indexes,
        _col_field_indexes=col_indexes,
        _page_field_indexes=page_indexes,
        _data_on_rows=-2 in row_indexes,
        _data_on_cols=-2 in col_indexes,
        _loc_first_header_row=(_int_or_none(location_node.get("firstHeaderRow")) or 0)
        if location_node is not None
        else 0,
        _loc_first_data_row=(_int_or_none(location_node.get("firstDataRow")) or 0) if location_node is not None else 0,
        _loc_first_data_col=(_int_or_none(location_node.get("firstDataCol")) or 0) if location_node is not None else 0,
        _row_items=_grid_items(root, "rowItems"),
        _col_items=_grid_items(root, "colItems"),
        _shared_items=shared_items,
        _field_items=field_items,
        _field_names=tuple(field_names),
    )


def pivots_in_package(
    package: Any, sheet_path: str, rels: dict[str, tuple[str, str | None, str]] | None = None
) -> list[LoadedPivotTable]:
    """Parse the pivot tables related from one worksheet part, in relationship order.

    ``rels`` is the sheet relationship map the loader already read
    (``{r:id: (target, mode, type)}``); passing it avoids parsing the sheet's
    ``.rels`` part a second time on every load.
    """
    rows = (
        [(resolve_part(sheet_path, target), kind, rid) for rid, (target, _mode, kind) in rels.items()]
        if rels is not None
        else _relationships(package, sheet_path)
    )
    pivot_parts = [
        target for target, kind, _rid in rows if kind.rsplit("/", 1)[-1] == "pivotTable" and target.endswith(".xml")
    ]
    if not pivot_parts:
        return []
    formats = _custom_formats(package)
    pivots: list[LoadedPivotTable] = []
    for part in dict.fromkeys(pivot_parts):
        if not package.has(part):
            continue
        pivot = read_pivot(package, part, sheet_path, formats)
        if pivot is not None:
            pivots.append(pivot)
    return pivots


def table_names_in_package(package: Any, sheet_path: str) -> set[str]:
    """The display names of the tables related from one worksheet part, case-folded."""
    names: set[str] = set()
    for target, kind, _rid in _relationships(package, sheet_path):
        if kind.rsplit("/", 1)[-1] != "table" or not package.has(target):
            continue
        try:
            root = safe_fromstring(package.get(target))
        except Exception:
            continue
        for attr in ("displayName", "name"):
            value = root.get(attr)
            if value:
                names.add(value.casefold())
    return names


def read_pivots(
    package: Any, sheet: Any, sheet_path: str, rels: dict[str, tuple[str, str | None, str]] | None = None
) -> None:
    """Attach the sheet's pivot tables (from its relationships) to the model."""
    sheet._pivots.extend(pivots_in_package(package, sheet_path, rels))


def _resolve_field_names(field_names: list[str], indexes: list[int]) -> tuple[str, ...]:
    return tuple(field_names[i] if 0 <= i < len(field_names) else str(i) for i in indexes if i >= 0)


def read_pivots_xlsb(package: Any, sheet: Any, sheet_path: str, formats: dict[int, str] | None = None) -> None:
    """Attach an XLSB sheet's pivot tables to the model, with the same editability rules as XLSX."""
    formats = formats or {}
    pivot_parts = [
        target
        for target, kind, _rid in _relationships(package, sheet_path)
        if kind.rsplit("/", 1)[-1] == "pivotTable" and target.endswith(".bin")
    ]
    for part in dict.fromkeys(pivot_parts):
        if not package.has(part):
            continue
        cache_part = _rel_target(package, part, "pivotCacheDefinition")
        field_names: list[str] = []
        source_name = source_sheet = source_ref = None
        records_part = None
        shared_items: dict[int, tuple[Any, ...]] = {}
        reasons: list[str] = []
        if cache_part and package.has(cache_part):
            field_names, source_name, source_sheet, source_ref, shared_items, cache_reasons = (
                decode_pivot_cache_details(package.get(cache_part))
            )
            reasons.extend(cache_reasons)
            records_part = _rel_target(package, cache_part, "pivotCacheRecords")
        facts = decode_pivot_table(package.get(part))

        row_fields = facts["row_fields"] or [i for i, axis in enumerate(facts["vd_axes"]) if axis & 0x01]
        col_fields = facts["col_fields"] or [i for i, axis in enumerate(facts["vd_axes"]) if axis & 0x02]
        data_fields: list[LoadedPivotField] = []
        for column, function, caption, numfmt, settings in facts["data_fields"]:
            fmt_id = int(numfmt) if numfmt else None
            field_name = field_names[column] if 0 <= column < len(field_names) else str(column)
            function_name = str(function)
            if column < 0:
                reasons.append("a data field without a source column is not editable")
            if any(settings):
                reasons.append("'show values as' calculations are not editable")
            if function_name not in SUPPORTED_PIVOT_FUNCTIONS:
                reasons.append(f"the {function_name!r} aggregation is not editable")
            data_fields.append(
                LoadedPivotField(
                    field=field_name,
                    function=function_name,
                    name=str(caption) if caption is not None else None,
                    number_format=(formats.get(fmt_id) or BUILTIN_FORMATS.get(fmt_id)) if fmt_id else None,
                    _num_fmt_id=fmt_id,
                )
            )
        sheet._pivots.append(
            LoadedPivotTable(
                name=str(facts["name"]),
                cache_id=int(facts["cache_id"]),
                location=str(facts["location"]),
                row_fields=_resolve_field_names(field_names, row_fields),
                col_fields=_resolve_field_names(field_names, col_fields),
                page_fields=_resolve_field_names(field_names, facts["page_fields"]),
                data_fields=data_fields,
                style=facts["style"] if isinstance(facts["style"], str) else None,
                autofit_columns=bool(facts["autofit_columns"]),
                data_caption=str(facts["data_caption"]),
                source_name=source_name,
                source_sheet=source_sheet,
                source_ref=source_ref,
                _part=part,
                _cache_part=cache_part,
                _records_part=records_part,
                _sheet_part=sheet_path,
                _supports_edit=not reasons,
                _unsupported_reason="; ".join(dict.fromkeys(reasons)) or None,
                _has_hidden_items=any(is_hidden for items in facts["field_items"].values() for _i, is_hidden in items),
                _row_field_indexes=tuple(facts["row_fields"]),
                _col_field_indexes=tuple(facts["col_fields"]),
                _page_field_indexes=tuple(facts["page_fields"]),
                _data_on_rows=-2 in facts["row_fields"],
                _data_on_cols=-2 in facts["col_fields"],
                _loc_first_header_row=int(facts["first_header_row"]),
                _loc_first_data_row=int(facts["first_data_row"]),
                _loc_first_data_col=int(facts["first_data_col"]),
                _row_items=tuple(facts["row_items"]),
                _col_items=tuple(facts["col_items"]),
                _shared_items=shared_items,
                _field_items=facts["field_items"],
                _field_names=tuple(field_names),
            )
        )


def _workbook_parts(package: Any, workbook_part: str, tail: str) -> list[str]:
    return [target for target, kind, _rid in _relationships(package, workbook_part) if kind.rsplit("/", 1)[-1] == tail]


def _pivot_slicer_cache_info(package: Any, part: str) -> dict[str, Any] | None:
    if not package.has(part):
        return None
    root = safe_fromstring(package.get(part))
    if _local(root.tag) != "slicerCacheDefinition":
        return None
    pivot_table = None
    pivot_tables = _child(root, "pivotTables")
    if pivot_tables is not None:
        first = _child(pivot_tables, "pivotTable")
        if first is not None:
            pivot_table = (first.get("name") or "", _int_or_none(first.get("tabId")) or 0)
    selected: tuple[int, ...] = ()
    item_count = 0
    data = _child(root, "data")
    tabular = _child(data, "tabular") if data is not None else None
    items = _child(tabular, "items") if tabular is not None else None
    if items is not None:
        item_count = _int_or_none(items.get("count")) or 0
        selected = tuple(
            _int_or_none(node.get("x")) or 0
            for node in _children(items, "i")
            if node.get("s") == "1" and _int_or_none(node.get("x")) is not None
        )
    return {
        "name": root.get("name") or "",
        "field": root.get("sourceName") or "",
        "pivot": pivot_table,
        "selected": selected,
        "item_count": item_count,
        "part": part,
    }


def _timeline_cache_info(package: Any, part: str) -> dict[str, Any] | None:
    if not package.has(part):
        return None
    root = safe_fromstring(package.get(part))
    if _local(root.tag) != "timelineCacheDefinition":
        return None
    pivot_table = None
    pivot_tables = _child(root, "pivotTables")
    if pivot_tables is not None:
        first = _child(pivot_tables, "pivotTable")
        if first is not None:
            pivot_table = (first.get("name") or "", _int_or_none(first.get("tabId")) or 0)
    start = end = None
    state = _child(root, "state")
    bounds = _child(state, "bounds") if state is not None else None
    if bounds is not None:
        start = _date_or_none(bounds.get("startDate"))
        end = _date_or_none(bounds.get("endDate"))
    return {
        "name": root.get("name") or "",
        "field": root.get("sourceName") or "",
        "pivot": pivot_table,
        "start": start,
        "end": end,
        "part": part,
    }


def _date_or_none(raw: str | None) -> datetime.date | None:
    if not raw:
        return None
    try:
        return datetime.date.fromisoformat(raw[:10])
    except ValueError:
        return None


def _drawing_part(rows: list) -> str | None:
    for target, kind, _rid in rows:
        if kind.rsplit("/", 1)[-1] == "drawing":
            return cast(str, target)
    return None


def _attach_timelines(package: Any, sheet: Any, sheet_path: str, workbook_part: str, rows: list) -> None:
    caches: dict[str, dict[str, Any]] = {}
    for part in _workbook_parts(package, workbook_part, "timelineCache"):
        info = _timeline_cache_info(package, part)
        if info is not None:
            caches[info["name"].casefold()] = info
    for target, kind, _rid in rows:
        if kind.rsplit("/", 1)[-1] != "timeline" or not package.has(target):
            continue
        root = safe_fromstring(package.get(target))
        for element in _children(root, "timeline"):
            info = caches.get((element.get("cache") or "").casefold())
            if info is None or info["pivot"] is None:
                continue
            pivot_name, tab_id = info["pivot"]
            sheet._timelines.append(
                LoadedTimeline(
                    name=element.get("name") or "",
                    cache_name=info["name"],
                    field=info["field"],
                    pivot_name=pivot_name,
                    tab_id=tab_id,
                    start=info["start"],
                    end=info["end"],
                    caption=element.get("caption") or "",
                    _part=target,
                    _cache_part=info.get("part"),
                    _sheet_part=sheet_path,
                    _drawing_part=_drawing_part(rows),
                    _anchor_name=element.get("name") or "",
                )
            )


def read_pivot_slicers(
    package: Any, sheet: Any, sheet_path: str, rels: dict[str, tuple[str, str | None, str]] | None = None
) -> None:
    """Attach the sheet's pivot slicers and timelines (XLSX parts are XML)."""
    rows = (
        [(resolve_part(sheet_path, target), kind, rid) for rid, (target, _mode, kind) in rels.items()]
        if rels is not None
        else _relationships(package, sheet_path)
    )
    caches: dict[str, dict[str, Any]] = {}
    for part in _workbook_parts(package, "xl/workbook.xml", "slicerCache"):
        info = _pivot_slicer_cache_info(package, part)
        if info is not None and info["pivot"] is not None:
            caches[info["name"].casefold()] = info
    for target, kind, _rid in rows:
        if kind.rsplit("/", 1)[-1] != "slicer" or not package.has(target):
            continue
        root = safe_fromstring(package.get(target))
        for element in _children(root, "slicer"):
            info = caches.get((element.get("cache") or "").casefold())
            if info is None:
                continue
            pivot_name, tab_id = info["pivot"]
            sheet._pivot_slicers.append(
                LoadedPivotSlicer(
                    name=element.get("name") or "",
                    cache_name=info["name"],
                    field=info["field"],
                    pivot_name=pivot_name,
                    tab_id=tab_id,
                    selected_items=info["selected"],
                    item_count=info["item_count"],
                    caption=element.get("caption") or "",
                    _part=target,
                    _cache_part=info.get("part"),
                    _sheet_part=sheet_path,
                    _drawing_part=_drawing_part(rows),
                    _anchor_name=element.get("name") or "",
                )
            )
    _attach_timelines(package, sheet, sheet_path, "xl/workbook.xml", rows)


def _decode_slicer_part_xlsb(data: bytes) -> list[tuple[str, str, str]]:
    """``(slicer name, cache name, caption)`` per BrtBeginSlicer in a slicers part."""
    found = []
    for record, payload in records(data):
        if record.record_id != 0x43B or len(payload) < 17:
            continue
        try:
            name, offset = read_wide(payload, 17)
            cache, offset = read_wide(payload, offset)
            caption, _end = read_wide(payload, offset)
        except (ValueError, struct.error, UnicodeDecodeError):
            continue
        found.append((name or "", cache or "", caption or ""))
    return found


def _decode_pivot_slicer_cache_xlsb(data: bytes) -> dict[str, Any] | None:
    """A pivot slicer cache part as a dict, or None for a table slicer cache."""
    info: dict[str, Any] = {"name": "", "field": "", "pivot": None, "selected": (), "item_count": 0}
    for record, payload in records(data):
        if record.record_id == 0x435:
            try:
                name, offset = read_wide(payload, 0)
                field, _end = read_wide(payload, offset)
            except (ValueError, UnicodeDecodeError):
                continue
            info["name"], info["field"] = name or "", field or ""
        elif record.record_id == 0x43D and len(payload) >= 8:
            count, tab_id = struct.unpack_from("<II", payload, 0)
            if count:
                try:
                    pivot_name, _end = read_wide(payload, 8)
                except (ValueError, UnicodeDecodeError):
                    pivot_name = ""
                info["pivot"] = (pivot_name or "", tab_id)
        elif record.record_id == 0x44E and len(payload) >= 4:
            count = struct.unpack_from("<I", payload, 0)[0]
            info["item_count"] = count
            info["selected"] = tuple(
                struct.unpack_from("<I", payload, 4 + 5 * i)[0]
                for i in range(count)
                if 9 + 5 * i <= len(payload) and payload[8 + 5 * i] == 1
            )
    return info if info["pivot"] is not None else None


def read_pivot_slicers_xlsb(package: Any, sheet: Any, sheet_path: str) -> None:
    """Attach the sheet's pivot slicers (binary caches) and timelines (XML parts)."""
    rows = _relationships(package, sheet_path)
    caches: dict[str, dict[str, Any]] = {}
    for part in _workbook_parts(package, "xl/workbook.bin", "slicerCache"):
        if not package.has(part):
            continue
        info = _decode_pivot_slicer_cache_xlsb(package.get(part))
        if info is not None:
            info["part"] = part
            caches[info["name"].casefold()] = info
    if caches:
        for target, kind, _rid in rows:
            if kind.rsplit("/", 1)[-1] != "slicer" or not package.has(target):
                continue
            for slicer_name, cache_name, caption in _decode_slicer_part_xlsb(package.get(target)):
                info = caches.get(cache_name.casefold())
                if info is None:
                    continue
                pivot_name, tab_id = info["pivot"]
                sheet._pivot_slicers.append(
                    LoadedPivotSlicer(
                        name=slicer_name,
                        cache_name=info["name"],
                        field=info["field"],
                        pivot_name=pivot_name,
                        tab_id=tab_id,
                        selected_items=info["selected"],
                        item_count=info["item_count"],
                        caption=caption,
                        _part=target,
                        _cache_part=info.get("part"),
                        _sheet_part=sheet_path,
                        _drawing_part=_drawing_part(rows),
                        _anchor_name=slicer_name,
                    )
                )
    _attach_timelines(package, sheet, sheet_path, "xl/workbook.bin", rows)


__all__ = [
    "pivots_in_package",
    "read_pivot",
    "read_pivot_slicers",
    "read_pivot_slicers_xlsb",
    "read_pivots",
    "read_pivots_xlsb",
    "table_names_in_package",
]
