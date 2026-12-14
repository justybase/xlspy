"""Read pivot table definitions from a loaded XLSX package into the model.

A pivot lives in ``xl/pivotTables/pivotTableN.xml``, related from the
worksheet; its cache definition (and usually its cache records) hang off the
pivot's own relationships. This reader only interprets those parts: the
rendered pivot cells stay ordinary cells, and Excel rebuilds them when the
file opens with ``refreshOnLoad``.
"""

from __future__ import annotations

from typing import Any

from ._metadata import local_name as _local
from ._safe_xml import fromstring as safe_fromstring
from ._xlsb_pivots import decode_pivot_cache, decode_pivot_table
from .comments import rels_path, resolve_part
from .pivots import SUPPORTED_PIVOT_FUNCTIONS, _SUBTOTAL_FUNCTIONS, LoadedPivotField, LoadedPivotTable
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


def _cache_details(
    package: Any, cache_part: str | None
) -> tuple[list[str], str | None, str | None, str | None, str | None, list[str]]:
    """Field names, source triple, records part and refusal reasons from a cache."""
    if not cache_part or not package.has(cache_part):
        return [], None, None, None, None, []
    root = safe_fromstring(package.get(cache_part))
    reasons: list[str] = []
    field_names: list[str] = []
    cache_fields = _child(root, "cacheFields")
    if cache_fields is not None:
        for cache_field in _children(cache_fields, "cacheField"):
            field_names.append(cache_field.get("name") or "")
            if cache_field.get("formula"):
                reasons.append("calculated cache fields are not editable")
            if _child(cache_field, "fieldGroup") is not None:
                reasons.append("grouped cache fields are not editable")
    source = _child(root, "cacheSource")
    worksheet_source = _child(source, "worksheetSource") if source is not None else None
    records_part = _rel_target(package, cache_part, "pivotCacheRecords")
    if worksheet_source is None:
        return field_names, None, None, None, records_part, reasons
    return (
        field_names,
        worksheet_source.get("name"),
        worksheet_source.get("sheet"),
        worksheet_source.get("ref"),
        records_part,
        reasons,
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


def _pivot_field_flags(root: Any, reasons: list[str]) -> bool:
    """Whether any pivot field hides items, collecting grouping refusals."""
    pivot_fields = _child(root, "pivotFields")
    if pivot_fields is None:
        return False
    hidden = False
    for pivot_field in _children(pivot_fields, "pivotField"):
        if _child(pivot_field, "fieldGroup") is not None:
            reasons.append("grouped pivot fields are not editable")
        items = _child(pivot_field, "items")
        if items is not None and any(item.get("h") == "1" for item in _children(items, "item")):
            hidden = True
    return hidden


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
    field_names, source_name, source_sheet, source_ref, records_part, reasons = _cache_details(package, cache_part)
    hidden = _pivot_field_flags(root, reasons)
    data_fields = _data_fields(root, field_names, formats, reasons)
    location_node = _child(root, "location")
    style_node = _child(root, "pivotTableStyleInfo")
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
    """Attach an XLSB sheet's pivot tables to the model, read-only for now."""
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
        if cache_part and package.has(cache_part):
            field_names, source_name, source_sheet, source_ref = decode_pivot_cache(package.get(cache_part))
            records_part = _rel_target(package, cache_part, "pivotCacheRecords")
        facts = decode_pivot_table(package.get(part))

        row_fields = facts["row_fields"] or [i for i, axis in enumerate(facts["vd_axes"]) if axis & 0x01]
        col_fields = facts["col_fields"] or [i for i, axis in enumerate(facts["vd_axes"]) if axis & 0x02]
        data_fields: list[LoadedPivotField] = []
        for column, function, caption, numfmt in facts["data_fields"]:
            fmt_id = int(numfmt) if numfmt else None
            field_name = field_names[column] if 0 <= column < len(field_names) else str(column)
            data_fields.append(
                LoadedPivotField(
                    field=field_name,
                    function=str(function),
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
                _supports_edit=False,
                _unsupported_reason="editing XLSB pivot tables is not supported yet",
                _field_names=tuple(field_names),
            )
        )


__all__ = ["pivots_in_package", "read_pivot", "read_pivots", "read_pivots_xlsb", "table_names_in_package"]
