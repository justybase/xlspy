"""Slicers and timelines: the filter buttons that drive a table or a pivot.

This module holds the options and the XLSX form; ``_xlsb_slicers`` writes XLSB.
A slicer is written as four things, in the layout Excel itself produces:

* a slicer part (``xl/slicers/sliceN.xml``) with the caption and the cache name,
* a cache part (``xl/slicerCaches/slicerCacheN.xml``) that names the table and
  the column (its 1-based position in the table),
* a drawing object in the sheet's ``drawingN.xml``, with a text fallback for
  Excel versions without slicers,
* a ``Slicer_<column>`` defined name, which Excel uses to link the cache.

A pivot slicer (``PivotSlicer``) drives one field of a pivot table written by
the same call instead: its cache names the pivot and lists the field's items,
and the drawing frame is the same. A timeline (``Timeline``) is the date
twin: a ``timelineCaches`` part with the date bounds, a ``timelines`` part
and a timeslicer drawing frame.
"""

from __future__ import annotations
from typing import Any

from dataclasses import dataclass
from dataclasses import field as _dc_field
import re
import xml.sax.saxutils as saxutils

from ._extlst import SLICER_DRAWING, SLICER_DRAWING_CHOICE, EXT_TABLE_SLICER_CACHE, X14, X15
from .refs import parse_cell_range
from .pivots import _BLANK, _MAIN_NS as _MAIN_NS
from ._text import _attr as _attr
import datetime as _datetime
import uuid as _uuid

_MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
_EMU_PER_PIXEL = 9525
# Excel's default item row height for a slicer, in EMU.
_ITEM_ROW_HEIGHT = 241300
_FALLBACK_TEXT = "This shape represents a table slicer. Table slicers are not supported in this version of Excel."


@dataclass(frozen=True, slots=True)
class Slicer:
    """A slicer filtering the table ``table`` by its column ``column``.

    ``table`` is the display name of an ``ExcelTable`` written to the same
    sheet in the same call, and ``column`` the header text of one of its
    columns. ``name`` (default: the column) and ``caption`` (default: the
    column) must be unique within the workbook for ``name``.

    Examples:
        A Region slicer beside a table on the same sheet:

        ```python
        from xlspy import ExcelTable, Slicer, XlsxWriter

        rows = [["Region", "Sales"], ["North", 120], ["South", 90], ["East", 75]]
        with XlsxWriter("slicer.xlsx") as workbook:
            workbook.add_sheet("Data")
            workbook.write_sheet(
                rows,
                tables=[ExcelTable("SalesTable", "A1:B4")],
                slicers=[Slicer("SalesTable", "Region", anchor="D2",
                                width=160, height=200, caption="Region")],
            )
        ```

        The slicer drives the table's filter; Excel shows it when the file
        opens. The table and slicer must be written by the same call.

    See Also:
        `ExcelTable` for the source range, and `PivotTable` for aggregation.
    """

    table: str
    column: str
    anchor: str = "H2"
    width: int = 144
    height: int = 180
    caption: str | None = None
    name: str | None = None
    columns: int = 1

    def __post_init__(self) -> None:
        for field_name in ("table", "column"):
            value = getattr(self, field_name)
            if not isinstance(value, str) or not value:
                raise ValueError(f"slicer {field_name} must be a non-empty string")
        if not isinstance(self.anchor, str):
            raise TypeError("slicer anchor must be an A1 cell such as 'H2'")
        first_col, first_row, last_col, last_row = parse_cell_range(self.anchor)
        if (first_col, first_row) != (last_col, last_row):
            raise ValueError(f"slicer anchor must be a single cell, got {self.anchor!r}")
        for field_name in ("width", "height", "columns"):
            value = getattr(self, field_name)
            if isinstance(value, bool) or not isinstance(value, int) or value <= 0:
                raise ValueError(f"slicer {field_name} must be a positive integer")
        for field_name in ("caption", "name"):
            value = getattr(self, field_name)
            if value is not None and (not isinstance(value, str) or not value):
                raise ValueError(f"slicer {field_name} must be a non-empty string or None")

    @property
    def display_name(self) -> str:
        """``name``, or the column name when none is set."""
        return self.name or self.column

    @property
    def display_caption(self) -> str:
        """``caption``, or the column name when none is set."""
        return self.caption or self.column

    @property
    def cache_name(self) -> str:
        """The defined name that links a slicer to its cache, e.g. ``Slicer_Region``."""
        return "Slicer_" + re.sub(r"\W", "_", self.column)


def _check_slicer_shape(anchor: Any, width: Any, height: Any, columns: Any) -> None:
    if not isinstance(anchor, str):
        raise TypeError("slicer anchor must be an A1 cell such as 'H2'")
    first_col, first_row, last_col, last_row = parse_cell_range(anchor)
    if (first_col, first_row) != (last_col, last_row):
        raise ValueError(f"slicer anchor must be a single cell, got {anchor!r}")
    for value in (width, height, columns):
        if isinstance(value, bool) or not isinstance(value, int) or value <= 0:
            raise ValueError("slicer width, height and columns must be positive integers")


@dataclass(frozen=True, slots=True)
class PivotSlicer:
    """A slicer filtering one field of the pivot table ``pivot``.

    ``pivot`` names a ``PivotTable`` written by the same call (its explicit
    ``name=`` or the generated ``PivotTable{n}``), ``field`` is one of its
    row, column or page fields. The slicer itself is placed on the sheet
    being written, at ``anchor``, and starts with every item selected.

    Examples:
        A Region slicer next to a pivot on the same sheet:

        ```python
        writer.write_sheet(
            rows,
            tables=[sales],
            pivots=[PivotTable(sales, rows="Region", values="Sales", name="ByRegion")],
            pivot_slicers=[PivotSlicer("ByRegion", "Region", anchor="F2")],
        )
        ```

    See Also:
        `Slicer` for a table column, `Timeline` for a date field, and
        `PivotTable` for the pivot itself.
    """

    pivot: str
    field: str
    anchor: str = "H2"
    width: int = 144
    height: int = 180
    caption: str | None = None
    name: str | None = None
    columns: int = 1

    def __post_init__(self) -> None:
        for required in (self.pivot, self.field):
            if not isinstance(required, str) or not required:
                raise ValueError("pivot slicer pivot and field must be non-empty strings")
        _check_slicer_shape(self.anchor, self.width, self.height, self.columns)
        for value in (self.caption, self.name):
            if value is not None and (not isinstance(value, str) or not value):
                raise ValueError("pivot slicer caption and name must be non-empty strings or None")

    @property
    def display_name(self) -> str:
        """``name``, or the field name when none is set."""
        return self.name or self.field

    @property
    def display_caption(self) -> str:
        """``caption``, or the field name when none is set."""
        return self.caption or self.field

    @property
    def cache_name(self) -> str:
        """The defined name that links the cache, e.g. ``Slicer_Region``."""
        return "Slicer_" + re.sub(r"\W", "_", self.field)


@dataclass(frozen=True, slots=True)
class Timeline:
    """A timeline filtering one date field of the pivot table ``pivot``.

    The timeline covers the field's whole date range at the month level and
    starts unfiltered; Excel shows it when the file opens. The pivot must be
    written by the same call, as for `PivotSlicer`, and the field may be any
    date column of its source table, in the layout or not.
    """

    pivot: str
    field: str
    anchor: str = "H2"
    width: int = 220
    height: int = 80
    caption: str | None = None
    name: str | None = None

    def __post_init__(self) -> None:
        for required in (self.pivot, self.field):
            if not isinstance(required, str) or not required:
                raise ValueError("timeline pivot and field must be non-empty strings")
        _check_slicer_shape(self.anchor, self.width, self.height, 1)
        for value in (self.caption, self.name):
            if value is not None and (not isinstance(value, str) or not value):
                raise ValueError("timeline caption and name must be non-empty strings or None")

    @property
    def columns(self) -> int:
        """Always 1: a timeline lays its levels out vertically, one column wide."""
        return 1

    @property
    def display_name(self) -> str:
        """``name``, or the field name when none is set."""
        return self.name or self.field

    @property
    def display_caption(self) -> str:
        """``caption``, or the field name when none is set."""
        return self.caption or self.field

    @property
    def cache_name(self) -> str:
        """The defined name that links the cache, e.g. ``Timeline_OrderDate``."""
        return "Timeline_" + re.sub(r"\W", "_", self.field)


def _pivot_specs_by_name(pivots: Any, used_names: Any = ()) -> dict[str, Any]:
    """Pivot specs by the name each will carry, simulating ``normalize_pivots``.

    Unnamed pivots take the generated ``PivotTable{n}`` names the writer
    assigns (skipping the ones already used workbook-wide), so a slicer or
    timeline can reference them by that name too.
    """
    by_name: dict[str, Any] = {}
    if pivots is None:
        return by_name
    if not isinstance(pivots, (list, tuple)):
        raise TypeError("pivots must be a list of PivotTable objects or None")
    names = {str(name).casefold() for name in used_names}
    for spec in pivots:
        if not hasattr(spec, "rows") or not hasattr(spec, "columns"):
            raise TypeError("pivots must be PivotTable instances")
        name = getattr(spec, "name", None)
        if name is None:
            index = len(names) + 1
            while f"pivottable{index}" in names:
                index += 1
            name = f"PivotTable{index}"
        names.add(name.casefold())
        by_name[name.casefold()] = spec
    return by_name


def timeline_bounds(
    render: Any, field_index: int, pivot_name: str, field: str
) -> tuple[_datetime.date, _datetime.date]:
    """The year bounds a timeline over ``field`` spans, from the feeder's field values."""
    dates = []
    for value in render.shared_items.get(field_index, ()):
        if isinstance(value, _datetime.datetime):
            dates.append(value.date())
        elif isinstance(value, _datetime.date):
            dates.append(value)
        elif value is not None and value is not _BLANK and value != "":
            raise ValueError(f"timeline field {field!r} of pivot {pivot_name!r} holds non-dates")
    if not dates:
        stats = render.value_stats.get(field_index)
        if stats is None or not stats.dates:
            raise ValueError(f"timeline field {field!r} of pivot {pivot_name!r} has no dates")
        if stats.count or stats.text:
            raise ValueError(f"timeline field {field!r} of pivot {pivot_name!r} holds non-dates")
        start = _datetime.date(stats.low_date.year, 1, 1)
        end = _datetime.date(stats.high_date.year + 1, 1, 1)
        return start, end
    return _datetime.date(min(dates).year, 1, 1), _datetime.date(max(dates).year + 1, 1, 1)


def normalize_pivot_slicers(
    slicers: Any,
    pivots: Any,
    used_names: set[str],
    used_caches: set[str],
    used_targets: set[tuple[str, str]],
    used_pivot_names: Any = (),
) -> list[PivotSlicer]:
    """Validate pivot slicers against this call's pivots and the names already used."""
    if not slicers:
        return []
    by_name = _pivot_specs_by_name(pivots, used_pivot_names)
    names, caches, targets = set(used_names), set(used_caches), set(used_targets)
    result = []
    for slicer in slicers:
        if not isinstance(slicer, PivotSlicer):
            raise TypeError("pivot_slicers must be PivotSlicer instances")
        pivot = by_name.get(slicer.pivot.casefold())
        if pivot is None:
            raise ValueError(f"pivot slicer pivot {slicer.pivot!r} is not a pivot written to this sheet")
        fields = (*pivot.rows, *pivot.columns, *pivot.filters)
        if slicer.field.casefold() not in {name.casefold() for name in fields}:
            raise ValueError(f"pivot field {slicer.field!r} is not a field of pivot {slicer.pivot!r}")
        key = (f"pivot:{slicer.pivot.casefold()}", slicer.field.casefold())
        if key in targets:
            raise ValueError(f"field {slicer.field!r} of pivot {slicer.pivot!r} already has a slicer")
        if slicer.display_name.casefold() in names:
            raise ValueError(f"duplicate slicer name {slicer.display_name!r}; pass name=")
        if slicer.cache_name.casefold() in caches:
            raise ValueError(f"slicer cache name {slicer.cache_name!r} is already used by another slicer")
        names.add(slicer.display_name.casefold())
        caches.add(slicer.cache_name.casefold())
        targets.add(key)
        result.append(slicer)
    return result


def normalize_timelines(
    timelines: Any,
    pivots: Any,
    used_names: set[str],
    used_caches: set[str],
    used_targets: set[tuple[str, str]],
    used_pivot_names: Any = (),
    tables: Any = None,
) -> list[Timeline]:
    """Validate timelines against this call's pivots and the names already used.

    The timeline field must be one of the pivot's row, column or page fields,
    or a column of its source table (Excel adds such a field as a page filter
    under the timeline); its dates are read from the source values at write
    time either way.
    """
    if not timelines:
        return []
    by_name = _pivot_specs_by_name(pivots, used_pivot_names)
    tables_by_name = {table.display_name.casefold(): table for table in (tables or [])}
    names, caches, targets = set(used_names), set(used_caches), set(used_targets)
    result = []
    for timeline in timelines:
        if not isinstance(timeline, Timeline):
            raise TypeError("timelines must be Timeline instances")
        pivot = by_name.get(timeline.pivot.casefold())
        if pivot is None:
            raise ValueError(f"timeline pivot {timeline.pivot!r} is not a pivot written to this sheet")
        axis_fields = {name.casefold() for name in (*pivot.rows, *pivot.columns, *pivot.filters)}
        table = tables_by_name.get(pivot.table_name.casefold())
        if timeline.field.casefold() in axis_fields:
            pass
        elif (
            table is not None
            and table.columns is not None
            and timeline.field.casefold() not in {name.casefold() for name in table.columns}
        ):
            raise ValueError(f"pivot field {timeline.field!r} is not a field of pivot {timeline.pivot!r}")
        # Otherwise the field is checked against the source header row at write time.
        key = (f"timeline:{timeline.pivot.casefold()}", timeline.field.casefold())
        if key in targets:
            raise ValueError(f"field {timeline.field!r} of pivot {timeline.pivot!r} already has a timeline")
        if timeline.display_name.casefold() in names:
            raise ValueError(f"duplicate timeline name {timeline.display_name!r}; pass name=")
        if timeline.cache_name.casefold() in caches:
            raise ValueError(f"timeline cache name {timeline.cache_name!r} is already used by another slicer")
        names.add(timeline.display_name.casefold())
        caches.add(timeline.cache_name.casefold())
        targets.add(key)
        result.append(timeline)
    return result


def pivot_cache_uid(pivot_name: str, cache_name: str) -> int:
    """The stable 32-bit id binding a pivot's slicer/timeline caches to its cache.

    Excel writes the same value into the pivot cache definition's extLst and
    into every slicer/timeline cache of that pivot, so it derives from the
    pivot alone (``cache_name`` is accepted for call-site symmetry).
    """
    return _uuid.uuid5(_uuid.NAMESPACE_URL, f"xlspy:pivot-slicer-cache:{pivot_name}").int & 0xFFFFFFFF or 1


def pivot_slicer_cache_xml(slicer: PivotSlicer, pivot_name: str, tab_id: int, cache_id: int, item_count: int) -> str:
    """The pivot slicer cache part: the pivot, its tab, and every item selected."""
    items = "".join(f'<i x="{index}" s="1"/>' for index in range(item_count))
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<slicerCacheDefinition xmlns="{X14}" '
        f'name="{_attr(slicer.cache_name)}" sourceName="{_attr(slicer.field)}">'
        f'<pivotTables><pivotTable tabId="{tab_id}" name="{_attr(pivot_name)}"/></pivotTables>'
        f'<data><tabular pivotCacheId="{cache_id}"><items count="{item_count}">{items}</items></tabular></data>'
        "</slicerCacheDefinition>"
    )


def _timeline_date_text(value: _datetime.date) -> str:
    return f"{value.isoformat()}T00:00:00"


def timeline_cache_xml(
    timeline: Timeline, pivot_name: str, tab_id: int, cache_id: int, start: _datetime.date, end: _datetime.date
) -> str:
    """The timeline cache part: the pivot and the date bounds it spans."""
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<timelineCacheDefinition xmlns="{X15}" '
        f'name="{_attr(timeline.cache_name)}" sourceName="{_attr(timeline.field)}">'
        f'<pivotTables><pivotTable tabId="{tab_id}" name="{_attr(pivot_name)}"/></pivotTables>'
        f'<state minimalRefreshVersion="6" lastRefreshVersion="6" pivotCacheId="{cache_id}" filterType="unknown">'
        f'<bounds startDate="{_timeline_date_text(start)}" endDate="{_timeline_date_text(end)}"/></state>'
        "</timelineCacheDefinition>"
    )


def timeline_part_xml(timeline: Timeline, scroll: _datetime.date) -> str:
    """The ``timelines`` part: one timeline at the month level, unfiltered."""
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<timelines xmlns="{X15}">'
        f'<timeline name="{_attr(timeline.display_name)}" cache="{_attr(timeline.cache_name)}" '
        f'caption="{_attr(timeline.display_caption)}" level="2" selectionLevel="2" '
        f'scrollPosition="{_timeline_date_text(scroll)}"/>'
        "</timelines>"
    )


_TIMESLICER_DRAWING = "http://schemas.microsoft.com/office/drawing/2012/timeslicer"
_TIMELINE_FALLBACK_TEXT = (
    "This shape represents a timeline. Timelines are supported in Excel 2013 and newer. "
    "Do not move or resize this shape."
)


def timeline_frame_xml(timeline: Timeline, object_id: int) -> str:
    """The drawing object for one timeline: a timeslicer frame, with a shape for old Excel."""
    first_col, first_row, _, _ = parse_cell_range(timeline.anchor)
    cx = timeline.width * _EMU_PER_PIXEL
    cy = timeline.height * _EMU_PER_PIXEL
    name = _attr(timeline.display_name)
    return (
        "<oneCellAnchor>"
        f"<from><col>{first_col}</col><colOff>0</colOff>"
        f"<row>{first_row}</row><rowOff>0</rowOff></from>"
        f'<ext cx="{cx}" cy="{cy}"/>'
        f'<mc:AlternateContent xmlns:mc="{_MC_NS}">'
        f'<mc:Choice xmlns:tsle="{_TIMESLICER_DRAWING}" Requires="tsle">'
        '<graphicFrame macro=""><nvGraphicFramePr>'
        f'<cNvPr id="{object_id}" name="{name}"/>'
        "<cNvGraphicFramePr/></nvGraphicFramePr>"
        '<xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xfrm>'
        f'<a:graphic><a:graphicData uri="{_TIMESLICER_DRAWING}">'
        f'<tsle:timeslicer xmlns:tsle="{_TIMESLICER_DRAWING}" name="{name}"/>'
        "</a:graphicData></a:graphic></graphicFrame>"
        "</mc:Choice>"
        "<mc:Fallback>"
        '<sp macro="" textlink=""><nvSpPr><cNvPr id="0" name=""/>'
        '<cNvSpPr><a:spLocks noTextEdit="1"/></cNvSpPr></nvSpPr>'
        '<spPr><a:xfrm><a:off x="0" y="0"/>'
        f'<a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
        '<a:solidFill><a:prstClr val="white"/></a:solidFill>'
        '<a:ln w="1"><a:solidFill><a:prstClr val="green"/></a:solidFill></a:ln></spPr>'
        '<txBody><a:bodyPr vertOverflow="clip" horzOverflow="clip"/><a:lstStyle/>'
        f'<a:p><a:r><a:rPr lang="en-US" sz="1100"/><a:t>{saxutils.escape(_TIMELINE_FALLBACK_TEXT)}</a:t>'
        "</a:r></a:p></txBody></sp>"
        "</mc:Fallback></mc:AlternateContent>"
        "<clientData/></oneCellAnchor>"
    )


@dataclass(slots=True)
class LoadedPivotSlicer:
    """A pivot slicer read from a loaded workbook (``ws.pivot_slicers``).

    ``selected_items`` are the shared-cache indexes currently selected.
    Editing ``selected_items``, ``name`` or ``caption`` (or removing the
    object from ``ws.pivot_slicers``) is saved when the workbook is saved.
    """

    name: str
    cache_name: str
    field: str
    pivot_name: str
    tab_id: int = 0
    selected_items: tuple[int, ...] = ()
    item_count: int = 0
    caption: str = ""
    # Where this slicer lives in the package it was loaded from, so removing
    # its pivot (or its sheet) can take the slicer with it.
    _part: str | None = _dc_field(default=None, repr=False, compare=False)
    _cache_part: str | None = _dc_field(default=None, repr=False, compare=False)
    _sheet_part: str | None = _dc_field(default=None, repr=False, compare=False)
    _drawing_part: str | None = _dc_field(default=None, repr=False, compare=False)
    _anchor_name: str | None = _dc_field(default=None, repr=False, compare=False)


@dataclass(slots=True)
class LoadedTimeline:
    """A timeline read from a loaded workbook (``ws.timelines``), bounds included.

    Editing ``start``/``end``, ``name`` or ``caption`` (or removing the
    object from ``ws.timelines``) is saved when the workbook is saved.
    """

    name: str
    cache_name: str
    field: str
    pivot_name: str
    tab_id: int = 0
    start: _datetime.date | None = None
    end: _datetime.date | None = None
    caption: str = ""
    _part: str | None = _dc_field(default=None, repr=False, compare=False)
    _cache_part: str | None = _dc_field(default=None, repr=False, compare=False)
    _sheet_part: str | None = _dc_field(default=None, repr=False, compare=False)
    _drawing_part: str | None = _dc_field(default=None, repr=False, compare=False)
    _anchor_name: str | None = _dc_field(default=None, repr=False, compare=False)


def normalize_slicers(
    slicers: Any, tables: Any, used_names: set[str], used_caches: set[str], used_targets: set[tuple[str, str]]
) -> list[Slicer]:
    """Validate slicers against this sheet's tables and the names already in the workbook.

    ``used_*`` hold casefolded names from earlier sheets; the caller adds the
    returned names to them once the sheet is accepted.
    """
    if not slicers:
        return []
    tables_by_name = {table.display_name.casefold(): table for table in tables}
    names = set(used_names)
    caches = set(used_caches)
    targets = set(used_targets)
    result = []
    for slicer in slicers:
        if not isinstance(slicer, Slicer):
            raise TypeError("slicers must be Slicer instances")
        table = tables_by_name.get(slicer.table.casefold())
        if table is None:
            raise ValueError(f"slicer table {slicer.table!r} is not a table written to this sheet")
        if not table.header_row:
            raise ValueError(f"slicer table {slicer.table!r} needs a header row")
        if table.columns is not None and slicer.column not in table.columns:
            raise ValueError(f"slicer column {slicer.column!r} is not a column of {slicer.table!r}")
        key = (slicer.table.casefold(), slicer.column.casefold())
        if key in targets:
            raise ValueError(f"column {slicer.column!r} of {slicer.table!r} already has a slicer")
        if slicer.display_name.casefold() in names:
            raise ValueError(f"duplicate slicer name {slicer.display_name!r}; pass name=")
        if slicer.cache_name.casefold() in caches:
            raise ValueError(f"slicer cache name {slicer.cache_name!r} is already used by another slicer")
        names.add(slicer.display_name.casefold())
        caches.add(slicer.cache_name.casefold())
        targets.add(key)
        result.append(slicer)
    return result


def slicer_part_xml(slicer: Slicer) -> str:
    """The ``slicers`` part: one ``slicer`` element with its caption and cache."""
    columns = f' columnCount="{slicer.columns}"' if slicer.columns != 1 else ""
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<slicers xmlns="{X14}">'
        f'<slicer name="{_attr(slicer.display_name)}" cache="{_attr(slicer.cache_name)}" '
        f'caption="{_attr(slicer.display_caption)}" rowHeight="{_ITEM_ROW_HEIGHT}"{columns}/>'
        "</slicers>"
    )


def slicer_cache_xml(slicer: Slicer, table_id: int, column_id: int) -> str:
    """The cache part: links the slicer to table ``table_id`` and column ``column_id``."""
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<slicerCacheDefinition xmlns="{X14}" xmlns:x="{_MAIN_NS}" '
        f'name="{_attr(slicer.cache_name)}" sourceName="{_attr(slicer.column)}">'
        f'<extLst><x:ext uri="{EXT_TABLE_SLICER_CACHE}" xmlns:x15="{X15}">'
        f'<x15:tableSlicerCache tableId="{table_id}" column="{column_id}"/>'
        "</x:ext></extLst></slicerCacheDefinition>"
    )


def slicer_frame_xml(slicer: Slicer, object_id: int) -> str:
    """The drawing object for one slicer: a ``sle`` frame, with a shape for old Excel.

    Excel reads the ``mc:Choice`` branch when it supports slicers and the
    ``mc:Fallback`` shape otherwise. The frame refers to the slicer by name,
    so it needs no relationship in the drawing part.
    """
    first_col, first_row, _, _ = parse_cell_range(slicer.anchor)
    cx = slicer.width * _EMU_PER_PIXEL
    cy = slicer.height * _EMU_PER_PIXEL
    name = _attr(slicer.display_name)
    return (
        "<oneCellAnchor>"
        f"<from><col>{first_col}</col><colOff>0</colOff>"
        f"<row>{first_row}</row><rowOff>0</rowOff></from>"
        f'<ext cx="{cx}" cy="{cy}"/>'
        f'<mc:AlternateContent xmlns:mc="{_MC_NS}">'
        f'<mc:Choice xmlns:sle15="{SLICER_DRAWING_CHOICE}" Requires="sle15">'
        '<graphicFrame macro=""><nvGraphicFramePr>'
        f'<cNvPr id="{object_id}" name="{name}"/>'
        "<cNvGraphicFramePr/></nvGraphicFramePr>"
        '<xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xfrm>'
        '<a:graphic><a:graphicData uri="' + SLICER_DRAWING + '">'
        f'<sle:slicer xmlns:sle="{SLICER_DRAWING}" name="{name}"/>'
        "</a:graphicData></a:graphic></graphicFrame>"
        "</mc:Choice>"
        "<mc:Fallback>"
        '<sp macro="" textlink=""><nvSpPr><cNvPr id="0" name=""/>'
        '<cNvSpPr><a:spLocks noTextEdit="1"/></cNvSpPr></nvSpPr>'
        '<spPr><a:xfrm><a:off x="0" y="0"/>'
        f'<a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
        '<a:solidFill><a:prstClr val="white"/></a:solidFill>'
        '<a:ln w="1"><a:solidFill><a:prstClr val="green"/></a:solidFill></a:ln></spPr>'
        '<txBody><a:bodyPr vertOverflow="clip" horzOverflow="clip"/><a:lstStyle/>'
        f'<a:p><a:r><a:rPr lang="en-US" sz="1100"/><a:t>{saxutils.escape(_FALLBACK_TEXT)}</a:t>'
        "</a:r></a:p></txBody></sp>"
        "</mc:Fallback></mc:AlternateContent>"
        "<clientData/></oneCellAnchor>"
    )


__all__ = [
    "LoadedPivotSlicer",
    "LoadedTimeline",
    "PivotSlicer",
    "Slicer",
    "Timeline",
    "normalize_pivot_slicers",
    "normalize_slicers",
    "normalize_timelines",
    "pivot_cache_uid",
    "pivot_slicer_cache_xml",
    "slicer_part_xml",
    "slicer_cache_xml",
    "slicer_frame_xml",
    "timeline_bounds",
    "timeline_cache_xml",
    "timeline_frame_xml",
    "timeline_part_xml",
]
