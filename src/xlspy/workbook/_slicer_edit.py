"""Save edits and removals of loaded pivot slicers and timelines.

The loader snapshots each loaded slicer's and timeline's editable facts
(``remember_slicers``). At save, a changed selection, name or caption (and a
timeline's date bounds) is patched into the slicer/timeline and cache parts
in place — the parts keep their identity and relationships — and an object
removed from ``ws.pivot_slicers``/``ws.timelines`` is pruned with its cache,
as when its pivot goes. Edits a save cannot make exactly (a different
cache, field or pivot; a hand-made object the file never held) are refused
before anything is written.
"""

from __future__ import annotations

import datetime
import re
import struct
from typing import Any

from .._slicer_cleanup import _drawing_anchor_spans, _element_span, _xml_attr_value, prune_slicers, staged_adapter
from .._text import _attr
from .._xlsb_metadata import read_wide, records, wide_string
from ..biff_utils import build_record
from ..exceptions import UnsupportedFeatureError
from ._objects import _Package, remember_slicers, slicer_signature, timeline_signature


def _slicer_key(obj: Any) -> tuple:
    """A loaded object's stable identity: its part and cache name."""
    if obj._part:
        return (obj._part, obj._cache_part or "", obj.cache_name.casefold())
    return ("id", id(obj))


def _slicer_diff(workbook: Any) -> tuple[list[tuple[Any, Any, tuple, str]], list[tuple[str, Any]], list[Any]]:
    """``(edits, removals, new objects)`` of loaded slicers and timelines."""
    edits: list[tuple[Any, Any, tuple, str]] = []
    removals: list[tuple[str, Any]] = []
    new_objects: list[Any] = []
    kinds = (
        ("slicer", "_saved_pivot_slicers", "_pivot_slicers", slicer_signature),
        ("timeline", "_saved_timelines", "_timelines", timeline_signature),
    )
    for sheet in workbook._sheets:
        for kind, saved_attr, current_attr, signature in kinds:
            saved = {_slicer_key(obj): (obj, sig) for obj, sig in getattr(sheet, saved_attr, []) or []}
            current_keys = set()
            for obj in getattr(sheet, current_attr, []) or []:
                key = _slicer_key(obj)
                current_keys.add(key)
                if key in saved:
                    if signature(obj) != saved[key][1]:
                        edits.append((sheet, obj, saved[key][1], kind))
                else:
                    new_objects.append(obj)
            for key, (obj, _sig) in saved.items():
                if key not in current_keys:
                    removals.append((kind, obj))
    return edits, removals, new_objects


def _slicer_bound_date(value: Any) -> datetime.date | None:
    if isinstance(value, datetime.datetime):
        return value.date()
    if isinstance(value, datetime.date):
        return value
    return None


def check_slicer_edits(workbook: Any) -> None:
    """Refuse slicer/timeline edits a save cannot make exactly, before anything is written."""
    edits, _removals, new_objects = _slicer_diff(workbook)
    for obj in new_objects:
        raise UnsupportedFeatureError(
            f"slicer or timeline {obj.name!r} was not loaded from this workbook; "
            "new pivot slicers and timelines cannot be added to a loaded workbook at save"
        )
    all_objects = [
        item
        for sheet in workbook._sheets
        for item in (*(getattr(sheet, "_pivot_slicers", []) or []), *(getattr(sheet, "_timelines", []) or []))
    ]
    for _sheet, obj, saved, kind in edits:
        if kind == "slicer":
            _old_name, old_cache, _old_caption, _old_selected, old_field, old_pivot = saved
            if obj.cache_name != old_cache or obj.field != old_field or obj.pivot_name != old_pivot:
                raise UnsupportedFeatureError(
                    f"slicer {obj.name!r}: changing its cache, field or pivot is not supported"
                )
            if not isinstance(obj.selected_items, (tuple, list)):
                raise TypeError(f"slicer {obj.name!r} selected_items must be a tuple of item indexes")
            seen = set()
            for index in obj.selected_items:
                if isinstance(index, bool) or not isinstance(index, int):
                    raise TypeError(f"slicer {obj.name!r} selected_items must hold item indexes (integers)")
                if index in seen:
                    raise ValueError(f"slicer {obj.name!r} selects item {index} twice")
                seen.add(index)
                if index < 0 or (obj.item_count and index >= obj.item_count):
                    raise ValueError(
                        f"slicer {obj.name!r} selects item {index}, but the field holds {obj.item_count} items"
                    )
        else:
            _old_name, old_cache, _old_caption, old_start, old_end, old_field, old_pivot = saved
            if obj.cache_name != old_cache or obj.field != old_field or obj.pivot_name != old_pivot:
                raise UnsupportedFeatureError(
                    f"timeline {obj.name!r}: changing its cache, field or pivot is not supported"
                )
            for bound in (obj.start, obj.end):
                if bound is not None and not isinstance(bound, (datetime.date, datetime.datetime)):
                    raise TypeError(f"timeline {obj.name!r} bounds must be dates")
            start, end = _slicer_bound_date(obj.start), _slicer_bound_date(obj.end)
            if (old_start is None) != (start is None) or (old_end is None) != (end is None):
                raise UnsupportedFeatureError(f"timeline {obj.name!r} has no bounds in the file to edit")
            if start is not None and end is not None and end < start:
                raise ValueError(f"timeline {obj.name!r} ends before it starts")
        if not isinstance(obj.name, str) or not obj.name:
            raise ValueError("slicer/timeline name must be a non-empty string")
        if not isinstance(obj.caption, str):
            raise TypeError("slicer/timeline caption must be a string")
        if any(item is not obj and item.name.casefold() == obj.name.casefold() for item in all_objects):
            raise ValueError(f"duplicate slicer/timeline name {obj.name!r}")


def _slicer_set_attr(tag_text: str, name: str, value: str) -> str:
    """Set one attribute on an XML opening tag, preserving the tag's other bytes."""
    pattern = re.compile(rf"(\s{name}\s*=\s*)(\"[^\"]*\"|'[^']*')")
    replacement = f'"{_attr(value)}"'
    if pattern.search(tag_text):
        return pattern.sub(lambda m: m.group(1) + replacement, tag_text, count=1)
    if tag_text.endswith("/>"):
        return tag_text[:-2].rstrip() + f" {name}={replacement}/>"
    return tag_text[:-1].rstrip() + f" {name}={replacement}>"


def _slicer_patch_xml_object(adapter: Any, obj: Any, old_name: str, tag: str) -> None:
    """Rewrite a slicer/timeline element's name and caption in its XML part."""
    data = adapter.get(obj._part)
    if data is None:
        return
    text = data.decode("utf-8")
    spans = _element_span(text, tag, lambda el: (_xml_attr_value(el, "name") or "").casefold() == old_name.casefold())
    if not spans:
        return
    start, end = spans[0]
    element = text[start:end]
    opening_match = re.match(r"<[^>]*>", element)
    if opening_match is None:
        return
    opening = _slicer_set_attr(opening_match.group(0), "name", obj.name)
    opening = _slicer_set_attr(opening, "caption", obj.caption)
    adapter.set(
        obj._part,
        (text[:start] + opening + element[opening_match.end() :] + text[end:]).encode("utf-8"),
    )


def _slicer_patch_bin_slicer(adapter: Any, obj: Any, old_name: str) -> None:
    """Rewrite a BrtBeginSlicer block's name and caption in an XLSB slicers part."""
    data = adapter.get(obj._part)
    if data is None:
        return
    found = list(records(data))
    for index, (record, payload) in enumerate(found):
        if record.record_id != 0x43B or len(payload) < 17:
            continue
        try:
            name, _offset = read_wide(payload, 17)
        except (ValueError, struct.error, UnicodeDecodeError):
            continue
        if (name or "").casefold() != old_name.casefold():
            continue
        end = next((j for j in range(index + 1, len(found)) if found[j][0].record_id == 0x43C), None)
        if end is None:
            return
        rebuilt = payload[:17] + wide_string(obj.name) + wide_string(obj.cache_name) + wide_string(obj.caption)
        block = build_record(0x43B, rebuilt) + build_record(0x43C)
        adapter.set(obj._part, data[: record.header_start] + block + data[found[end][0].data_end :])
        return


def _slicer_rename_anchor(adapter: Any, obj: Any, old_name: str, frame_tag: str) -> None:
    if obj.name == old_name:
        return
    drawing = obj._drawing_part
    if not drawing:
        return
    data = adapter.get(drawing)
    if data is None:
        return
    text = data.decode("utf-8")
    spans = _element_span(
        text, frame_tag, lambda el: (_xml_attr_value(el, "name") or "").casefold() == old_name.casefold()
    )
    if not spans:
        return
    start, end = spans[0]
    element = text[start:end]
    opening_match = re.match(r"<[^>]*>", element)
    if opening_match is None:
        return
    opening = _slicer_set_attr(opening_match.group(0), "name", obj.name)
    text = text[:start] + opening + element[opening_match.end() :] + text[end:]
    # The frame's shape carries the same name on its cNvPr; rename it too.
    for anchor_start, anchor_end in _drawing_anchor_spans(text):
        segment = text[anchor_start:anchor_end]
        if frame_tag not in segment:
            continue

        def _rename_shape(match: re.Match[str]) -> str:
            tag = match.group(0)
            if (_xml_attr_value(tag, "name") or "").casefold() == old_name.casefold():
                return _slicer_set_attr(tag, "name", obj.name)
            return tag

        renamed = re.sub(r"<(?:[\w.-]+:)?cNvPr\b[^>]*>", _rename_shape, segment)
        if renamed != segment:
            text = text[:anchor_start] + renamed + text[anchor_end:]
        break
    adapter.set(drawing, text.encode("utf-8"))
    obj._anchor_name = obj.name


def _slicer_item_xml(prefix: str, index: int, selected: Any) -> str:
    marked = ' s="1"' if index in selected else ""
    return f'<{prefix}i x="{index}"{marked}/>'


def _slicer_write_selection_xml(adapter: Any, obj: Any) -> None:
    data = adapter.get(obj._cache_part)
    if data is None:
        return
    text = data.decode("utf-8")
    match = re.search(r"<([\w.-]+:)?items\b[^>]*>(.*?)</(?:[\w.-]+:)?items\s*>", text, re.S)
    if match is None:
        match = re.search(r"<([\w.-]+:)?items\b[^>]*?/>", text)
        if match is None:
            raise UnsupportedFeatureError(f"slicer {obj.name!r}: its cache holds no items to edit")
        opening = match.group(0)
        prefix = match.group(1) or ""
        count = obj.item_count or int(_xml_attr_value(opening, "count") or 0)
        items = "".join(_slicer_item_xml(prefix, index, obj.selected_items) for index in range(count))
        opening = _slicer_set_attr(opening, "count", str(count))
        if opening.endswith("/>"):
            opening = opening[:-2] + ">"
        replacement = opening + items + f"</{prefix}items>"
        adapter.set(obj._cache_part, (text[: match.start()] + replacement + text[match.end() :]).encode("utf-8"))
        return
    opening_match = re.match(r"<[^>]*>", match.group(0))
    if opening_match is None:
        raise UnsupportedFeatureError(f"slicer {obj.name!r}: its cache items element cannot be parsed")
    opening = opening_match.group(0)
    count = obj.item_count or int(_xml_attr_value(opening, "count") or 0)
    prefix = match.group(1) or ""
    items = "".join(_slicer_item_xml(prefix, index, obj.selected_items) for index in range(count))
    adapter.set(
        obj._cache_part,
        (
            text[: match.start()]
            + _slicer_set_attr(opening, "count", str(count))
            + items
            + text[match.start() + len(opening) + len(match.group(2)) :]
        ).encode("utf-8"),
    )


def _slicer_write_selection_bin(adapter: Any, obj: Any) -> None:
    data = adapter.get(obj._cache_part)
    if data is None:
        return
    for record, payload in records(data):
        if record.record_id != 0x44E or len(payload) < 4:
            continue
        existing = struct.unpack_from("<I", payload, 0)[0]
        count = obj.item_count or existing
        selected = set(obj.selected_items)
        rebuilt = struct.pack("<I", count) + b"".join(
            struct.pack("<IB", index, 1 if index in selected else 0) for index in range(count)
        )
        adapter.set(
            obj._cache_part, data[: record.header_start] + build_record(0x44E, rebuilt) + data[record.data_end :]
        )
        return
    raise UnsupportedFeatureError(f"slicer {obj.name!r}: its cache holds no items to edit")


def _slicer_write_timeline_bounds(adapter: Any, obj: Any) -> None:
    data = adapter.get(obj._cache_part)
    if data is None:
        return
    text = data.decode("utf-8")
    match = re.search(r"<([\w.-]+:)?bounds\b[^>]*?/>", text)
    if match is None:
        raise UnsupportedFeatureError(f"timeline {obj.name!r}: its cache holds no bounds to edit")
    tag = _slicer_set_attr(match.group(0), "startDate", _slicer_bound_date(obj.start).isoformat() + "T00:00:00")  # type: ignore[union-attr]
    tag = _slicer_set_attr(tag, "endDate", _slicer_bound_date(obj.end).isoformat() + "T00:00:00")  # type: ignore[union-attr]
    adapter.set(obj._cache_part, (text[: match.start()] + tag + text[match.end() :]).encode("utf-8"))


def _slicer_apply_edit(adapter: Any, sheet: Any, obj: Any, saved: tuple, kind: str) -> None:
    old_name = saved[0]
    if kind == "slicer":
        if tuple(obj.selected_items) != saved[3]:
            if obj._cache_part.endswith(".bin"):
                _slicer_write_selection_bin(adapter, obj)
            else:
                _slicer_write_selection_xml(adapter, obj)
        if obj.name != old_name or obj.caption != saved[2]:
            if obj._part.endswith(".bin"):
                _slicer_patch_bin_slicer(adapter, obj, old_name)
            else:
                _slicer_patch_xml_object(adapter, obj, old_name, "slicer")
            _slicer_rename_anchor(adapter, obj, old_name, "slicer")
    else:
        start, end = _slicer_bound_date(obj.start), _slicer_bound_date(obj.end)
        obj.start, obj.end = start, end
        if (start, end) != (saved[3], saved[4]):
            _slicer_write_timeline_bounds(adapter, obj)
        if obj.name != old_name or obj.caption != saved[2]:
            _slicer_patch_xml_object(adapter, obj, old_name, "timeline")
            _slicer_rename_anchor(adapter, obj, old_name, "timeslicer")


def _slicer_drop_defined_names(workbook: Any, names: list[str]) -> None:
    for name in names:
        try:
            workbook.defined_names.remove(name)
        except (KeyError, ValueError):
            pass


def save_slicer_edits(workbook: Any, updater: Any) -> None:
    """Apply loaded slicer/timeline edits and removals to the staged package."""
    edits, removals, new_objects = _slicer_diff(workbook)
    if new_objects:
        check_slicer_edits(workbook)  # raises with the refusal
    if not edits and not removals:
        return
    package = _Package(updater)
    sheet_names = [getattr(sheet, "_original_title", None) or sheet.title for sheet in workbook._sheets]
    adapter = staged_adapter(package, sheet_names)
    for sheet, obj, saved, kind in edits:
        _slicer_apply_edit(adapter, sheet, obj, saved, kind)
    if removals:
        pruned = prune_slicers(adapter, objects=[(kind, obj.name) for kind, obj in removals])
        _slicer_drop_defined_names(workbook, pruned.cache_names)
    package.commit()
    for sheet in workbook._sheets:
        remember_slicers(sheet)
