"""XlsbWriter worksheet record stream for one sheet."""

from __future__ import annotations

from typing import Any
import datetime
import math
from decimal import Decimal
from dataclasses import dataclass, field, replace
import struct
from collections.abc import Iterable
import io
import shutil
import tempfile
from . import _zip_threads
from ._accel import encode_xlsb_row, encode_xlsb_row_inline, xlsb_row_has_formatted as accel_row_has_formatted
from ._widths import ColumnWidthMeter
from .formats import DEFAULT_DATE_FORMAT, DEFAULT_DATETIME_FORMAT, _is_formatted_cell, _unwrap_cell
from .excel_dates import datetime_to_serial
from .styles import (
    HYPERLINK_STYLE,
    Style,
    merge_styles,
    parse_cell_range,
    styles_for_row,
    _date_cell_xf,
    _record_cell_xf,
    _style_ids_for_row,
    _xf_for_style_format,
)
from .biff_utils import build_record
from ._xlsb_print import FIT_TO_PAGE_BIT, FIT_TO_PAGE_BYTE, print_records
from ._xlsb_validation import validations_bin
from .rich_text import CellRichText
from .exceptions import UnsupportedFeatureError
from .formulas import ArrayFormula, DataTableFormula, Formula
from .hyperlinks import Hyperlink
from ._scalars import is_pandas_missing, native_cell_value, plain_value
from ._errors import CellError
from ._xlsb_slicers import (
    sheet_slicers_bin,
    sheet_timelines_bin,
)
from ._xlsb_sparklines import sparklines_bin
from ._writer_common import FilterData, SheetSpec
from ._xlsb_writer_consts import (
    _BRT_BEGIN_MERGE_CELLS,
    _BRT_DRAWING,
    _BRT_END_MERGE_CELLS,
    _BRT_HLINK,
    _BRT_MERGE_CELL,
    _hlink_payload,
)
from ._xlsb_writer_host import _XlsbWriterHost
from ._xlsb_formulas import ArrayValue, formula_cell
from ._xlsb_ignored_errors import ignored_errors_bin
from ._xlsb_metadata import replace_records, sheet_protection_bin, wide_string
from ._xlsb_sort import range_ref, sort_state_records


# Rows are encoded into a memory buffer that is written out once it passes this size.
_BUFFER_SIZE = 65536

# BrtWsDim sits at a fixed place in the sheet head: its record header at bytes
# 29-31 of the template, its payload (rwFirst, rwLast, colFirst, colLast) at 32-47.
_WS_DIM_HEADER = b"\x94\x01\x10"
_WS_DIM_OFFSET = 32
# The body of a sheet larger than the row buffer is spooled until its dimension
# is known; each spool (raw and compressed) moves to disk past this size.
_SPOOL_MAX_BYTES = 1 << 20


# Cells the native encoders' hook leaves to the Python encoder.
_XLSB_PYTHON_CELLS = (
    Formula,
    ArrayFormula,
    DataTableFormula,
    Hyperlink,
    CellRichText,
    CellError,
    ArrayValue,
    datetime.date,
)
# The one-byte error code of a BrtCellError, from its Excel label.
_ERROR_CODE_IDS = {
    "#NULL!": 0,
    "#DIV/0!": 7,
    "#VALUE!": 15,
    "#REF!": 23,
    "#NAME?": 29,
    "#NUM!": 36,
    "#N/A": 42,
    "#GETTING_DATA": 43,
}


def _link_rid(link: Hyperlink, link_rids: dict, start: int) -> str | None:
    """The relationship id of an external link's target, one per target."""
    if link.is_internal:
        return None
    rid = link_rids.get(link.target)
    if rid is None:
        rid = link_rids[link.target] = f"rId{start + len(link_rids)}"
    return rid


class _UsedRange:
    """The used range of the sheet written so far, for BrtWsDim.

    Excel's rule, checked against the files it saves: the rows span every row
    with a cell record or a row header that is not the default one (a height,
    a hidden flag or an outline level, even without cells); the columns span
    every cell record (values, formulas, styled blanks, array members). A row
    header with default values and no cells does not count. An unused sheet
    keeps (0, 0, 0, 0)."""

    __slots__ = ("first_row", "last_row", "first_col", "last_col")

    def __init__(self) -> None:
        self.first_row = self.last_row = self.first_col = self.last_col = -1

    def add_row(self, row: int) -> None:
        if self.first_row < 0 or row < self.first_row:
            self.first_row = row
        if row > self.last_row:
            self.last_row = row

    def add_cols(self, first_col: int, last_col: int) -> None:
        if self.first_col < 0 or first_col < self.first_col:
            self.first_col = first_col
        if last_col > self.last_col:
            self.last_col = last_col

    def payload(self) -> bytes:
        if self.first_row < 0:
            return bytes(16)
        if self.first_col < 0:
            return struct.pack("<IIII", self.first_row, self.last_row, 0, 0)
        return struct.pack("<IIII", self.first_row, self.last_row, self.first_col, self.last_col)


@dataclass
class _BinRowState:
    row_styles: dict[int, Style]
    last_cell: int
    has_formatted: bool
    outline_level: int
    outline_hidden: bool
    outline_collapsed: bool


@dataclass
class _BinSheetState:
    used: _UsedRange
    stream_width: int = 0
    last_written: int = -1
    row_idx: int = -1
    array_end: int = -1
    heights: dict = field(default_factory=dict)
    hidden_rows: set[int] = field(default_factory=set)
    custom_rows: set[int] = field(default_factory=set)
    hyperlinks: list[Any] = field(default_factory=list)
    array_ranges: list[Any] = field(default_factory=list)


class _SheetSpool:
    """The body of a sheet part (rows and tail) while its head waits for BrtWsDim.

    BrtWsDim comes before the rows, but the used range is known only after them.
    The body flushed from the row buffer goes to a raw spool and, when the archive
    compresses on a worker thread, through a DeflateSegment at the same time, as
    the XLSX writer does for ``<dimension>``; ``finish`` then writes the patched
    head, the compressed body and the tail as one deflate stream. A sheet whose
    body never leaves the row buffer is written to the archive directly."""

    __slots__ = ("_zf", "_name", "_raw", "_compressed", "_segment")

    def __init__(self, zf: Any, name: str) -> None:
        self._zf = zf
        self._name = name
        self._raw: Any = None
        self._compressed: Any = None
        self._segment: Any = None

    def write(self, data: bytes) -> None:
        if self._raw is None:
            self._raw = tempfile.SpooledTemporaryFile(max_size=_SPOOL_MAX_BYTES)
            if self._zf.threaded_deflate():
                self._compressed = tempfile.SpooledTemporaryFile(max_size=_SPOOL_MAX_BYTES)
                self._segment = _zip_threads.DeflateSegment(
                    self._zf.deflate_pool(), self._zf.compresslevel, self._compressed
                )
        self._raw.write(data)
        if self._segment is not None:
            self._segment.write(data)

    def finish(self, head: bytes, tail: bytes) -> None:
        """Write ``head``, the spooled body and ``tail`` as the archive member."""
        raw = self._raw
        if raw is not None:
            raw.seek(0)
        if self._segment is not None:
            self._segment.finish()
            self._segment = None
            self._compressed.seek(0)
            _zip_threads.replay_member(self._zf, self._name, head, raw, self._compressed, tail)
            return
        with self._zf.open(self._name, "w") as member:
            member.write(head)
            if raw is not None:
                shutil.copyfileobj(raw, member, _BUFFER_SIZE)
            member.write(tail)

    def close(self) -> None:
        """Drop the spools; also when writing the sheet failed."""
        if self._segment is not None:
            self._segment.cancel()
            self._segment = None
        for spool in (self._raw, self._compressed):
            if spool is not None:
                spool.close()
        self._raw = self._compressed = None


def _set_dimension(head: bytearray, dimension: bytes) -> None:
    """Write the BrtWsDim payload into the sheet head (see _WS_DIM_OFFSET)."""
    if head[_WS_DIM_OFFSET - 3 : _WS_DIM_OFFSET] != _WS_DIM_HEADER:
        raise RuntimeError("internal error: BrtWsDim is not at its template offset in the sheet head")
    head[_WS_DIM_OFFSET : _WS_DIM_OFFSET + 16] = dimension


def _flush(buffer: io.BytesIO, spool: _SheetSpool) -> None:
    spool.write(buffer.getvalue())
    buffer.seek(0)
    buffer.truncate()


def _flush_if_full(buffer: io.BytesIO, spool: _SheetSpool) -> None:
    if buffer.tell() > _BUFFER_SIZE:
        _flush(buffer, spool)


class _XlsbBinMixin(_XlsbWriterHost):
    """Methods of the writer class, mixed into it; see the facade module."""

    def _write_worksheet_bin(
        self,
        part_name: str,
        worksheet_data: Iterable[list[Any]],
        worksheet_index: int,
        spec: SheetSpec,
        *,
        drawing_rel: str | None = None,
        table_rel_ids: list[str] | None = None,
        comment_vml_rid: str | None = None,
        link_rids: dict | None = None,
        link_rid_start: int = 2,
        slicer_rel: str | None = None,
        timeline_rel: str | None = None,
    ) -> None:
        # The checked options travel as one object; these locals feed the record
        # writer and the tail of the sheet.
        widths = spec.widths
        autofit = spec.autofit
        hidden_cols = spec.hidden_cols
        heights = spec.heights or {}
        hidden_row_set = spec.hidden_rows
        auto_filter_ref = spec.auto_filter_ref
        row_outline = spec.row_outline
        col_outline = spec.col_outline
        header_rows = spec.header_rows
        auto_filter = spec.auto_filter
        filter_cells = [
            (r1, c1, c2)
            for table in spec.tables
            if table.header_row
            for c1, r1, c2, _r2 in (parse_cell_range(table.ref),)
        ]
        buffer = io.BytesIO()
        spool = _SheetSpool(self._zf, part_name)
        try:
            if link_rids is None:
                link_rids = {}
            sheet_name = self._worksheet_data[worksheet_index][0]
            self._write_sheet_head(buffer, spec)
            # The head stays aside until the rows give its dimension and the
            # column widths, which are measured as the rows stream past.
            head = bytearray(buffer.getvalue())
            autofit_rows, autofit_padding = autofit
            button_rows = {header_rows - 1, *(r for r, _c1, _c2 in filter_cells)}
            if auto_filter_ref is not None:
                button_rows.add(parse_cell_range(auto_filter_ref)[1])
            meter = ColumnWidthMeter(
                lambda r, length: styles_for_row(r, length, spec.style_ranges, spec.header_style),
                autofit_rows,
                button_rows,
            )
            buffer.seek(0)
            buffer.truncate()
            state = self._write_bin_rows(
                buffer,
                spool,
                iter(worksheet_data),
                spec,
                sheet_name,
                link_rids,
                link_rid_start,
                meter,
            )
            data_rows = state.row_idx + 1
            row_idx = self._write_rows_after_data(
                buffer,
                spool,
                state.row_idx,
                state.last_written,
                array_ranges=state.array_ranges,
                row_outline=row_outline,
                heights=heights,
                hidden_row_set=hidden_row_set,
                style_ranges=spec.style_ranges,
                header_style=spec.header_style,
                sheet_name=sheet_name,
                used=state.used,
            )
            for c1, r1, c2, r2 in state.array_ranges:
                # Every cell of an array formula's range gets a record.
                state.used.add_row(r1)
                state.used.add_row(r2)
                state.used.add_cols(c1, c2)
            self._write_sheet_tail(
                buffer,
                row_idx,
                worksheet_index,
                state.stream_width,
                data_rows,
                spec,
                state.hyperlinks,
                drawing_rel,
                table_rel_ids,
                comment_vml_rid,
                slicer_rel,
                timeline_rel,
            )
            _set_dimension(head, state.used.payload())
            head += self._sheet_columns(
                meter,
                autofit_padding,
                state.stream_width,
                data_rows,
                header_rows,
                auto_filter,
                auto_filter_ref,
                filter_cells,
                widths,
                hidden_cols,
                col_outline,
            )
            spool.finish(bytes(head), buffer.getvalue())
        finally:
            spool.close()

    def _write_bin_rows(
        self,
        buffer: io.BytesIO,
        spool: _SheetSpool,
        data_iterator: Iterable[list[Any]],
        spec: SheetSpec,
        sheet_name: str,
        link_rids: dict,
        link_rid_start: int,
        meter: ColumnWidthMeter,
    ) -> _BinSheetState:
        """Stream the rows, choosing the native encoder or the Python one per row."""
        # Rows with a custom height or hidden flag cannot use the fast C
        # encoder, which only emits default row headers.
        heights = spec.heights or {}
        hidden_rows = spec.hidden_rows
        state = _BinSheetState(
            used=_UsedRange(),
            heights=heights,
            hidden_rows=hidden_rows,
            custom_rows=set(heights) | set(hidden_rows),
        )
        pending_links: list[Any] = []
        cell_hook = self._bin_cell_hook(sheet_name, pending_links)
        row_style_ids_cache: dict[Any, Any] = {}
        measure_until = meter.limit
        fast_add, slow_rows = meter.fast_add, meter.slow_rows
        for row_idx, row in enumerate(data_iterator):
            state.row_idx = row_idx
            prepared = self._prepare_bin_row(
                row_idx,
                row,
                state,
                spec,
                meter,
                measure_until,
                fast_add,
                slow_rows,
            )
            if prepared is None:
                continue
            state.last_written = row_idx
            if self._encode_native_bin_row(
                buffer,
                spool,
                row,
                row_idx,
                prepared,
                state,
                spec,
                pending_links,
                row_style_ids_cache,
                cell_hook,
                link_rids,
                link_rid_start,
            ):
                continue
            height_twips = self._row_height_twips(state.heights[row_idx]) if row_idx in state.heights else None
            self._write_python_row(
                buffer,
                row,
                row_idx,
                prepared.row_styles,
                height_twips=height_twips,
                hidden=row_idx in state.hidden_rows or prepared.outline_hidden,
                outline_level=prepared.outline_level,
                outline_collapsed=prepared.outline_collapsed,
                array_ranges=state.array_ranges,
                hyperlinks=state.hyperlinks,
                link_rids=link_rids,
                link_rid_start=link_rid_start,
                style_ranges=spec.style_ranges,
                header_style=spec.header_style,
                sheet_name=sheet_name,
            )
            if state.array_ranges:
                state.array_end = max(r2 for _c1, _r1, _c2, r2 in state.array_ranges)
            if buffer.tell() > _BUFFER_SIZE:
                _flush(buffer, spool)
        return state

    def _bin_cell_hook(self, sheet_name: str, pending_links: list[Any]) -> Any:
        """The native encoder's hook for cells only the Python row writer handles."""
        fmt_xf_map = self._fmt_xf
        formula_context = self._formula_context

        def cell_hook(cell: Any, col: int, style: int, row: int) -> Any:
            if isinstance(cell, (ArrayFormula, DataTableFormula)):
                # The Python encoder writes the array formula (or refuses a
                # data-table formula) once the whole row reaches it.
                return NotImplemented
            if isinstance(cell, Formula):
                if cell.array_ref is not None:
                    return NotImplemented
                if cell.spill_ref is not None:
                    # The array group is written by the Python encoder.
                    return NotImplemented
                return formula_cell(cell, col, style, formula_context(), sheet=sheet_name, row=row)
            if isinstance(cell, CellRichText):
                # Rich text is a string of the shared table under a tuple key (see
                # _write_rich_str); without runs it is plain text. With inline
                # strings the native inline encoder takes the same table for
                # these cells only (see encode_xlsb_row_inline).
                text, runs = self._rich_runs(cell)
                if not runs:
                    return text
                self._sst_has_rich = True
                return "rich", text, runs
            if isinstance(cell, Hyperlink):
                # The link's xf, once the Python encoder has written a link
                # in this range style (see _write_python_row).
                xf = fmt_xf_map.get(("link", style))
                text = cell.display_text
                if xf is None or type(text) is not str:
                    return NotImplemented
                pending_links.append((row, col, cell))
                return text, xf
            return native_cell_value(cell, _XLSB_PYTHON_CELLS)

        return cell_hook

    def _prepare_bin_row(
        self,
        row_idx: int,
        row: list[Any],
        state: _BinSheetState,
        spec: SheetSpec,
        meter: ColumnWidthMeter,
        measure_until: int | float,
        fast_add: Any,
        slow_rows: frozenset[int],
    ) -> _BinRowState | None:
        """Measure and account one row; return None when it needs no record."""
        row_styles = styles_for_row(row_idx, len(row), spec.style_ranges, spec.header_style)
        if row_idx < measure_until:
            if fast_add is not None and row_idx not in slow_rows:
                fast_add(row, row_styles or None)
            else:
                meter.add(row_idx, row, row_styles)
        # The last entry that gets a cell record (anything but None).
        last_cell = len(row) - 1
        while last_cell >= 0 and row[last_cell] is None:
            last_cell -= 1
        # Only a value past the width seen so far can widen it; a
        # (None, format) entry holds no value.
        for col_idx in range(last_cell, state.stream_width - 1, -1):
            cell = row[col_idx]
            if cell is not None and _unwrap_cell(cell) is not None:
                state.stream_width = col_idx + 1
                break
        c_has_formatted = accel_row_has_formatted(row)
        if c_has_formatted is None:
            has_formatted = any(_is_formatted_cell(c) for c in row if c is not None)
        else:
            has_formatted = c_has_formatted

        row_outline = spec.row_outline
        if row_outline is None:
            outline_level, outline_hidden, outline_collapsed = 0, False, False
        else:
            outline_level, outline_hidden = row_outline.state_at(row_idx)
            outline_collapsed = row_outline.collapsed_at(row_idx)
        if (
            len(row) == 0
            and row_idx > state.array_end
            and not row_styles
            and not outline_level
            and not outline_collapsed
            and row_idx not in state.custom_rows
        ):
            # An empty row with no height, flags or style needs no row record;
            # XLSB rows carry their own index, so the gap is kept.
            return None
        # The used range (see _UsedRange): every entry that is not None gets a
        # cell record, and so does a None with a range style (a styled blank).
        # Array members are added after the rows.
        if row_styles:
            styled_first, styled_last = min(row_styles), max(row_styles)
            if styled_last > last_cell:
                last_cell = styled_last
        else:
            styled_first = None
        if last_cell >= 0:
            first_cell = 0
            scan_end = min(last_cell, len(row) - 1)
            while first_cell < scan_end and row[first_cell] is None:
                first_cell += 1
            if styled_first is not None and styled_first < first_cell:
                first_cell = styled_first
            state.used.add_cols(first_cell, last_cell)
        if last_cell >= 0 or (row_idx in state.custom_rows or outline_level or outline_collapsed or outline_hidden):
            # As in Excel, a row is used when it has cells or a row header
            # that is not the default one (height, hidden, outline).
            state.used.add_row(row_idx)
        return _BinRowState(
            row_styles=row_styles,
            last_cell=last_cell,
            has_formatted=has_formatted,
            outline_level=outline_level,
            outline_hidden=outline_hidden,
            outline_collapsed=outline_collapsed,
        )

    def _encode_native_bin_row(
        self,
        buffer: io.BytesIO,
        spool: _SheetSpool,
        row: list[Any],
        row_idx: int,
        prepared: _BinRowState,
        state: _BinSheetState,
        spec: SheetSpec,
        pending_links: list[Any],
        row_style_ids_cache: dict[Any, Any],
        cell_hook: Any,
        link_rids: dict,
        link_rid_start: int,
    ) -> bool:
        """Write a row with the native encoder; False sends it to the Python path."""
        use_native = row_idx > state.array_end and (not prepared.has_formatted or self._fmt_xf)
        style_ids = None
        if use_native and prepared.row_styles:
            if prepared.has_formatted:
                # Only look styles up: the Python encoder registers the
                # styles of formatted cells in its own order.
                try:
                    style_ids = _style_ids_for_row(
                        prepared.row_styles,
                        len(row),
                        self._style_xf_map.__getitem__,
                        row_style_ids_cache,
                    )
                except KeyError:
                    use_native = False
            else:
                style_ids = _style_ids_for_row(
                    prepared.row_styles,
                    len(row),
                    self._register_style,
                    row_style_ids_cache,
                )
        if not use_native:
            return False
        # Styled dates resolve their xf through fmt_xf as well, so the
        # encoder needs it on rows without formatted cells too.
        fmt_xf = self._fmt_xf or None
        row_header = None
        if row_idx in state.custom_rows or prepared.outline_level or prepared.outline_collapsed:
            row_header = self._row_header_record(
                row_idx,
                max(len(row) - 1, 0),
                self._row_height_twips(state.heights[row_idx]) if row_idx in state.heights else None,
                row_idx in state.hidden_rows or prepared.outline_hidden,
                prepared.outline_level,
                prepared.outline_collapsed,
            )
        cell_data = None
        if pending_links:
            pending_links.clear()  # from a row that went to Python
        if self._use_shared_strings:
            c_result = encode_xlsb_row(
                row,
                self._shared_strings_dict,
                self._shared_strings,
                self._sst_unique_count,
                self._sst_all_count,
                row_idx,
                style_ids,
                fmt_xf,
                row_header,
                cell_hook,
            )
            if c_result is not None:
                cell_data, self._sst_unique_count, self._sst_all_count = c_result
        else:
            result = encode_xlsb_row_inline(
                row,
                row_idx,
                style_ids,
                fmt_xf,
                row_header,
                cell_hook,
                self._shared_strings_dict,
                self._shared_strings,
                self._sst_unique_count,
                self._sst_all_count,
            )
            if result is not None:
                cell_data, self._sst_unique_count, self._sst_all_count = result
        if cell_data is None:
            return False
        for link_row, link_col, link in pending_links:
            state.hyperlinks.append((link_row, link_col, link, _link_rid(link, link_rids, link_rid_start)))
        buffer.write(cell_data)
        if buffer.tell() > _BUFFER_SIZE:
            _flush(buffer, spool)
        return True

    def _write_sheet_head(
        self,
        buffer: io.BytesIO,
        spec: SheetSpec,
    ) -> None:
        """Write the records before the column widths (sheet properties, view,
        pane, selection, format info); ``_sheet_columns`` writes the rest."""
        freeze_panes = spec.freeze_panes
        row_outline = spec.row_outline
        col_outline = spec.col_outline
        if spec.tab_key is None:
            head = self._sheet1Bytes[:54]
        else:
            # Bytes 9-16 are brtcolorTab, the BrtColor inside BrtWsProp.
            head = self._sheet1Bytes[:9] + self._color_payload(spec.tab_key) + self._sheet1Bytes[17:54]
        if spec.print_settings is not None and spec.print_settings.fit_to_page:
            # The BrtWsProp payload starts at byte 6; fFitToPage is in its second byte.
            patched = bytearray(head)
            patched[6 + FIT_TO_PAGE_BYTE] |= FIT_TO_PAGE_BIT
            head = bytes(patched)
        buffer.write(head)
        # First flag byte of BrtBeginWsView: fDspGrid (0x04), fDspRwCol,
        # fDspZeros, fSelected (0x40, first sheet only) and fDspRuler.
        view_flags = 0xDC if self._sheet_number == 1 else 0x9C
        headers, zeros, right_to_left = spec.view
        if not spec.show_grid_lines:
            view_flags &= ~0x04
        if not headers:
            view_flags &= ~0x08  # fDspRwCol
        if not zeros:
            view_flags &= ~0x10  # fDspZeros
        if right_to_left:
            view_flags |= 0x20  # fRightToLeft
        buffer.write(bytes((view_flags,)))
        self._sheet_number += 1

        view_tail = self._sheet1Bytes[55:84]
        if spec.zoom is not None:
            # wScale and wScaleNormal of BrtBeginWsView ([MS-XLSB] 2.4.304),
            # payload offsets 18 and 20.
            scale = struct.pack("<HH", spec.zoom, spec.zoom)
            view_tail = view_tail[:17] + scale + view_tail[21:]
        buffer.write(view_tail)

        buffer.write(self._pane_record(freeze_panes))

        # The last two bytes of BrtWsFmtInfo are the maximum row and column
        # outline levels; the template holds zeros.
        outline_levels = bytes(
            (
                row_outline.max_level if row_outline is not None else 0,
                col_outline.max_level if col_outline is not None else 0,
            )
        )
        if freeze_panes is None:
            buffer.write(self._sheet1Bytes[84:157])
        else:
            buffer.write(self._selection_record(freeze_panes))
            # Template offsets 84..123 hold the default BrtSel record; the
            # remainder (EndWsView .. BrtWsFmtInfo) is layout-independent.
            buffer.write(self._sheet1Bytes[123:157])
        buffer.write(outline_levels)

    def _sheet_columns(
        self,
        meter: ColumnWidthMeter,
        padding: float,
        stream_width: int,
        data_rows: int,
        header_rows: int,
        auto_filter: bool | None,
        auto_filter_ref: str | None,
        filter_cells: Any,
        widths: Any,
        hidden_cols: Any,
        col_outline: Any,
    ) -> bytes:
        """The column widths and BrtBeginSheetData, the end of the sheet head."""
        end_col = max(stream_width, 1)
        # Filter buttons widen their header cells: the explicit range, or the
        # default one over the columns with values when data follows the header.
        if auto_filter is not False:
            if auto_filter_ref is not None:
                c1, r1, c2, _r2 = parse_cell_range(auto_filter_ref)
                filter_cells = [*filter_cells, (r1, c1, c2)]
            elif data_rows > header_rows and stream_width > 0:
                filter_cells = [*filter_cells, (header_rows - 1, 0, stream_width - 1)]
        buffer = io.BytesIO()
        self._write_cols_width(
            buffer,
            0,
            end_col,
            meter.widths(end_col, filter_cells, padding),
            widths,
            hidden_cols,
            col_outline,
        )
        # Template offsets 159..177 hold BrtBeginSheetData plus the complete
        # ACCELLTABLE block (ACBegin/RwDescent/ACEnd); rows follow directly.
        buffer.write(self._sheet1Bytes[159:177])
        return buffer.getvalue()

    def _write_python_row(
        self,
        buffer: io.BytesIO,
        row: Any,
        row_idx: int,
        row_styles: dict[int, Style],
        *,
        height_twips: int | None,
        hidden: bool,
        outline_level: int,
        outline_collapsed: bool,
        array_ranges: list[Any],
        hyperlinks: list[Any],
        link_rids: dict,
        link_rid_start: int,
        style_ranges: Any,
        header_style: Style | None,
        sheet_name: str,
    ) -> None:
        """Write one row cell by cell: the path for rows the native encoder does not
        take (formulas, hyperlinks, rich text, array members, unregistered styles).

        Array formulas started here are added to ``array_ranges`` and hyperlinks to
        ``hyperlinks`` (with their relationship ids in ``link_rids``)."""
        shared_strings_dict = self._shared_strings_dict
        shared_strings_append = self._shared_strings.append
        row, row_styles, last_col = self._prepare_python_row(
            row, row_idx, row_styles, array_ranges, style_ranges, header_style
        )

        row_header_position = buffer.tell()
        buffer.write(
            self._row_header_record(
                row_idx,
                last_col,
                height_twips,
                hidden,
                outline_level,
                outline_collapsed,
            )
        )

        row_cells = enumerate(row)
        write_scalar = self._write_python_scalar
        write_special = self._write_python_special
        python_link_cell = self._python_link_cell
        python_xf_index = self._python_xf_index
        write_blank = self._write_python_blank
        for col_idx, cell in row_cells:
            if cell is not None and type(cell).__module__.startswith("pandas") and is_pandas_missing(cell):
                cell = None  # NaT, NA: an empty cell
            if cell is None:
                write_blank(buffer, row_styles, col_idx)
                continue

            overlay = None
            if _is_formatted_cell(cell):
                cell, overlay = cell
            cell = plain_value(cell)
            cell_style = row_styles.get(col_idx)
            link_base = None
            if isinstance(cell, Hyperlink):
                cell, cell_style, overlay, link_base = python_link_cell(
                    cell,
                    cell_style,
                    overlay,
                    row_idx,
                    col_idx,
                    link_rids,
                    link_rid_start,
                    hyperlinks,
                )
            xf_index, has_custom_fmt = python_xf_index(overlay, cell_style)
            if link_base is not None:
                self._fmt_xf.setdefault(("link", link_base), xf_index)

            if cell is None:
                # (None, format) or (None, Style): a formatted cell without a
                # value, written like a blank with a range style (BrtCellBlank).
                self._write_bin_blank(buffer, col_idx, xf_index)
            elif not write_scalar(
                buffer,
                cell,
                col_idx,
                row_idx,
                xf_index,
                has_custom_fmt,
                shared_strings_dict,
                shared_strings_append,
            ):
                last_col = write_special(
                    buffer,
                    row_cells,
                    cell,
                    col_idx,
                    row_idx,
                    row_styles,
                    xf_index,
                    has_custom_fmt,
                    array_ranges,
                    row_header_position,
                    last_col,
                    shared_strings_dict,
                    shared_strings_append,
                    sheet_name,
                )

    def _prepare_python_row(
        self,
        row: Any,
        row_idx: int,
        row_styles: dict[int, Style],
        array_ranges: list[Any],
        style_ranges: Any,
        header_style: Style | None,
    ) -> tuple[Any, dict[int, Style], int]:
        """Fill array members of the row and return ``(row, styles, last column)``."""
        last_col = max(len(row) - 1, 0)
        if not array_ranges:
            return row, row_styles, last_col
        row = list(row)
        for c1, r1, c2, r2 in array_ranges:
            if r1 < row_idx <= r2:
                row.extend([None] * max(0, c2 + 1 - len(row)))
                for col in range(c1, c2 + 1):
                    value = _unwrap_cell(row[col]) if row[col] is not None else None
                    if isinstance(value, Formula):
                        raise ValueError("overlapping array formulas")
                    row[col] = ArrayValue(r1, c1, value)
        last_col = max(0, len(row) - 1)
        row_styles = styles_for_row(row_idx, len(row), style_ranges, header_style)
        return row, row_styles, last_col

    def _python_link_cell(
        self,
        cell: Any,
        cell_style: Any,
        overlay: Any,
        row_idx: int,
        col_idx: int,
        link_rids: dict,
        link_rid_start: int,
        hyperlinks: list[Any],
    ) -> tuple[Any, Any, Any, Any]:
        """Resolve a hyperlink cell and record its BrtHLink relationship."""
        if isinstance(overlay, str):
            raise TypeError("a hyperlink cell cannot carry a number format; style the cell instead")
        link_base = None
        if overlay is None:
            # The native encoder's hook writes the next links in this
            # range style with the xf found under ("link", its xf).
            link_base = 0 if cell_style is None else self._style_xf_map.get(cell_style)
        # The link look sits under the range style and the cell's
        # own style, as in the XLSX writer.
        cell_style = merge_styles(HYPERLINK_STYLE, merge_styles(cell_style, overlay))
        hyperlinks.append((row_idx, col_idx, cell, _link_rid(cell, link_rids, link_rid_start)))
        return cell.display_text, cell_style, None, link_base

    def _python_xf_index(self, overlay: Any, cell_style: Any) -> tuple[int, bool]:
        """The XF index and whether the cell carries an explicit format."""
        if overlay is not None:
            if cell_style is not None:
                # The range style is registered too, as XlsxWriter does: the
                # native encoder finds the cell's xf under (range style xf,
                # format), so the following rows need not come here.
                base_xf = self._register_style(cell_style)
                xf_index = _xf_for_style_format(
                    cell_style,
                    overlay,
                    self._register_style,
                    self._style_format_xf,
                )
                _record_cell_xf(self._fmt_xf, self._fmt_xf_styles, base_xf, overlay, xf_index)
            else:
                if isinstance(overlay, str):
                    xf_index = self._register_format(overlay)
                else:
                    xf_index = self._register_style(overlay)
                _record_cell_xf(self._fmt_xf, self._fmt_xf_styles, None, overlay, xf_index)
            return xf_index, True
        if cell_style is not None:
            return self._register_style(cell_style), True
        return 0, False

    def _write_python_blank(self, buffer: io.BytesIO, row_styles: dict[int, Style], col_idx: int) -> None:
        cell_style = row_styles.get(col_idx)
        if cell_style is not None:
            xf_index = self._register_style(cell_style)
            self._write_bin_blank(buffer, col_idx, xf_index)

    @staticmethod
    def _write_bin_blank(buffer: io.BytesIO, col_idx: int, xf_index: int) -> None:
        buffer.write(b"\x01\x08")
        buffer.write(struct.pack("<II", col_idx, xf_index))

    def _write_python_scalar(
        self,
        buffer: io.BytesIO,
        cell: Any,
        col_idx: int,
        row_idx: int,
        xf_index: int,
        has_custom_fmt: bool,
        shared_strings_dict: dict,
        shared_strings_append: Any,
    ) -> bool:
        """Write a scalar cell; return False for the formula/rich-text path."""
        style_ref = xf_index if has_custom_fmt else 0
        if isinstance(cell, CellError):
            label = cell[6:] if cell.startswith("error:") else str(cell)
            buffer.write(b"\x03\x09")
            buffer.write(struct.pack("<IIB", col_idx, style_ref, _ERROR_CODE_IDS.get(label, 15)))
            return True
        if isinstance(cell, str):
            if has_custom_fmt:
                self._write_str(buffer, cell, shared_strings_dict, shared_strings_append, row_idx, col_idx, xf_index)
            else:
                self._write_str(buffer, cell, shared_strings_dict, shared_strings_append, row_idx, col_idx)
            return True
        if isinstance(cell, bool):
            buffer.write(b"\x04\x09")
            buffer.write(struct.pack("<IIB", col_idx, style_ref, 1 if cell else 0))
            return True
        if isinstance(cell, int):
            self._write_python_int(
                buffer,
                cell,
                col_idx,
                row_idx,
                style_ref,
                xf_index,
                has_custom_fmt,
                shared_strings_dict,
                shared_strings_append,
            )
            return True
        if isinstance(cell, (float, Decimal)):
            if not math.isfinite(float(cell)):
                raise ValueError("numeric cell values must be finite")
            buffer.write(b"\x05\x10")
            buffer.write(struct.pack("<IId", col_idx, style_ref, float(cell)))
            return True
        if isinstance(cell, datetime.datetime):
            if not 1900 <= cell.year <= 9999:
                self._write_python_text(
                    buffer,
                    str(cell),
                    col_idx,
                    row_idx,
                    xf_index,
                    has_custom_fmt,
                    shared_strings_dict,
                    shared_strings_append,
                )
                return True
            excel_date = datetime_to_serial(cell)
            style = (
                1
                if not has_custom_fmt
                else _date_cell_xf(
                    self._fmt_xf,
                    self._xf_styles,
                    self._register_style,
                    xf_index,
                    DEFAULT_DATETIME_FORMAT,
                    True,
                )
            )
            buffer.write(b"\x05\x10")
            buffer.write(struct.pack("<IId", col_idx, style, excel_date))
            return True
        if isinstance(cell, datetime.date):
            if not 1900 <= cell.year <= 9999:
                self._write_python_text(
                    buffer,
                    str(cell),
                    col_idx,
                    row_idx,
                    xf_index,
                    has_custom_fmt,
                    shared_strings_dict,
                    shared_strings_append,
                )
                return True
            excel_date = datetime_to_serial(cell)
            style = (
                2
                if not has_custom_fmt
                else _date_cell_xf(
                    self._fmt_xf,
                    self._xf_styles,
                    self._register_style,
                    xf_index,
                    DEFAULT_DATE_FORMAT,
                    False,
                )
            )
            buffer.write(b"\x05\x10")
            buffer.write(struct.pack("<IId", col_idx, style, excel_date))
            return True
        return False

    def _write_python_int(
        self,
        buffer: io.BytesIO,
        cell: int,
        col_idx: int,
        row_idx: int,
        style_ref: int,
        xf_index: int,
        has_custom_fmt: bool,
        shared_strings_dict: dict,
        shared_strings_append: Any,
    ) -> None:
        if -536870912 <= cell <= 536870911:
            rk_val = (cell << 2) | 0b10
            buffer.write(b"\x02\x0c")
            buffer.write(struct.pack("<IIi", col_idx, style_ref, rk_val))
            return
        try:
            number = float(cell)
        except OverflowError:
            # Past the float range: the digits, as text (as the native encoder writes them).
            self._write_python_text(
                buffer,
                str(cell),
                col_idx,
                row_idx,
                xf_index,
                has_custom_fmt,
                shared_strings_dict,
                shared_strings_append,
            )
        else:
            buffer.write(b"\x05\x10")
            buffer.write(struct.pack("<IId", col_idx, style_ref, number))

    def _write_python_text(
        self,
        buffer: io.BytesIO,
        text: str,
        col_idx: int,
        row_idx: int,
        xf_index: int,
        has_custom_fmt: bool,
        shared_strings_dict: dict,
        shared_strings_append: Any,
    ) -> None:
        if has_custom_fmt:
            self._write_str(buffer, text, shared_strings_dict, shared_strings_append, row_idx, col_idx, xf_index)
        else:
            self._write_str(buffer, text, shared_strings_dict, shared_strings_append, row_idx, col_idx)

    def _write_python_special(
        self,
        buffer: io.BytesIO,
        row_cells: Any,
        cell: Any,
        col_idx: int,
        row_idx: int,
        row_styles: dict[int, Style],
        xf_index: int,
        has_custom_fmt: bool,
        array_ranges: list[Any],
        row_header_position: int,
        last_col: int,
        shared_strings_dict: dict,
        shared_strings_append: Any,
        sheet_name: str,
    ) -> int:
        """Formulas, array members and rich text; returns the new last column."""
        if isinstance(cell, ArrayFormula):
            cell = Formula(cell.text, array_ref=cell.ref)
        elif isinstance(cell, DataTableFormula):
            raise UnsupportedFeatureError("an XLSB workbook cannot store a data-table formula; write it to XLSX")
        if isinstance(cell, Formula):
            return self._write_python_formula(
                buffer,
                row_cells,
                cell,
                col_idx,
                row_idx,
                row_styles,
                xf_index,
                has_custom_fmt,
                array_ranges,
                row_header_position,
                last_col,
                sheet_name,
            )
        if array_ranges and isinstance(cell, ArrayValue):
            buffer.write(
                formula_cell(
                    cell,
                    col_idx,
                    xf_index if has_custom_fmt else 0,
                    self._formula_context(),
                    sheet=sheet_name,
                    row=row_idx,
                )
            )
        elif isinstance(cell, CellRichText):
            self._write_rich_str(
                buffer,
                cell,
                shared_strings_dict,
                shared_strings_append,
                row_idx,
                col_idx,
                xf_index if has_custom_fmt else None,
            )
        else:
            self._write_python_text(
                buffer,
                str(cell),
                col_idx,
                row_idx,
                xf_index,
                has_custom_fmt,
                shared_strings_dict,
                shared_strings_append,
            )
        return last_col

    def _write_python_formula(
        self,
        buffer: io.BytesIO,
        row_cells: Any,
        cell: Formula,
        col_idx: int,
        row_idx: int,
        row_styles: dict[int, Style],
        xf_index: int,
        has_custom_fmt: bool,
        array_ranges: list[Any],
        row_header_position: int,
        last_col: int,
        sheet_name: str,
    ) -> int:
        """Write a formula cell, its array followers and the row-header width."""
        spill = cell.spill_ref is not None and cell.array_ref is None
        formula = replace(cell, array_ref=cell.spill_ref, spill_ref=None) if spill else cell
        if spill:
            self._has_dynamic = True
            buffer.write(build_record(0x31, struct.pack("<I", 1)))
        buffer.write(
            formula_cell(
                formula,
                col_idx,
                xf_index if has_custom_fmt else 0,
                self._formula_context(),
                sheet=sheet_name,
                row=row_idx,
            )
        )
        if formula.array_ref is None:
            return last_col
        bounds = parse_cell_range(formula.array_ref)
        c1, r1, c2, r2 = bounds
        if any(not (c2 < a or c1 > c or r2 < b or r1 > d) for a, b, c, d in array_ranges):
            raise ValueError("overlapping array formulas")
        array_ranges.append(bounds)
        if c2 > last_col:
            position = buffer.tell()
            buffer.seek(row_header_position + 2 + 21)
            buffer.write(struct.pack("<I", c2))
            buffer.seek(position)
            last_col = c2
        for follower_col in range(c1 + 1, c2 + 1):
            _, cache = next(row_cells, (follower_col, None))
            cache = _unwrap_cell(cache) if cache is not None else None
            if isinstance(cache, Formula):
                raise ValueError("overlapping array formulas")
            follower_style = row_styles.get(follower_col)
            style = self._register_style(follower_style) if follower_style is not None else 0
            buffer.write(
                formula_cell(
                    ArrayValue(r1, c1, cache),
                    follower_col,
                    style,
                    self._formula_context(),
                    sheet=sheet_name,
                    row=row_idx,
                )
            )
        return last_col

    def _write_rows_after_data(
        self,
        buffer: io.BytesIO,
        spool: _SheetSpool,
        row_idx: int,
        last_written: int,
        *,
        array_ranges: list[Any],
        row_outline: Any,
        heights: dict,
        hidden_row_set: Any,
        style_ranges: Any,
        header_style: Style | None,
        sheet_name: str,
        used: _UsedRange,
    ) -> int:
        """Write the row records that follow the last data row: skipped empty rows at
        the end, the rows of array formulas that reach past the data, and grouped
        rows past the data. Returns the index of the last row; every row record
        written is added to ``used``."""
        # Empty rows at the end of the data were skipped in the loop; their records are
        # written now, so the sheet keeps its shape (an empty frame is still one row).
        for trailing_row in range(last_written + 1, row_idx + 1):
            # Default headers without cells: not part of the used range.
            buffer.write(self._row_header_record(trailing_row, 0, None, False, 0, False))
        if array_ranges:
            final_row = max(bounds[3] for bounds in array_ranges)
            for extra_row in range(row_idx + 1, final_row + 1):
                active = [bounds for bounds in array_ranges if bounds[1] <= extra_row <= bounds[3]]
                final_col = max((bounds[2] for bounds in active), default=0)
                # Array rows past the data keep the row options of real rows.
                if row_outline is None:
                    extra_level, extra_hidden, extra_collapsed = 0, False, False
                else:
                    extra_level, extra_hidden = row_outline.state_at(extra_row)
                    extra_collapsed = row_outline.collapsed_at(extra_row)
                buffer.write(
                    self._row_header_record(
                        extra_row,
                        final_col,
                        self._row_height_twips(heights[extra_row]) if extra_row in heights else None,
                        extra_row in hidden_row_set or extra_hidden,
                        extra_level,
                        extra_collapsed,
                    )
                )
                extra_styles = styles_for_row(extra_row, final_col + 1, style_ranges, header_style)
                for c1, r1, c2, r2 in active:
                    for col in range(c1, c2 + 1):
                        style = self._register_style(extra_styles[col]) if col in extra_styles else 0
                        buffer.write(
                            formula_cell(
                                ArrayValue(r1, c1), col, style, self._formula_context(), sheet=sheet_name, row=extra_row
                            )
                        )
                _flush_if_full(buffer, spool)
            row_idx = max(row_idx, final_row)

        if row_outline is not None:
            # Grouped rows and summary rows past the data get an empty BrtRowHdr.
            for extra_idx in row_outline.indices_from(row_idx + 1):
                height_twips = None
                if extra_idx in heights:
                    height_twips = self._row_height_twips(heights[extra_idx])
                outline_level, outline_hidden = row_outline.state_at(extra_idx)
                used.add_row(extra_idx)
                buffer.write(
                    self._row_header_record(
                        extra_idx,
                        0,
                        height_twips,
                        extra_idx in hidden_row_set or outline_hidden,
                        outline_level,
                        row_outline.collapsed_at(extra_idx),
                    )
                )
                _flush_if_full(buffer, spool)

        return row_idx

    def _write_sheet_tail(
        self,
        buffer: io.BytesIO,
        row_idx: int,
        worksheet_index: int,
        stream_width: int,
        data_rows: int,
        spec: SheetSpec,
        hyperlinks: list[Any],
        drawing_rel: str | None,
        table_rel_ids: list[str] | None,
        comment_vml_rid: Any,
        slicer_rel: str | None,
        timeline_rel: str | None = None,
    ) -> None:
        """Write the records after the rows: protection, auto filter, merged cells,
        conditional formats, validations, hyperlinks, print settings, drawing, table
        parts, sparklines, slicers and BrtEndSheet."""
        if spec.sheet_protection is None:
            buffer.write(self._sheet1Bytes[218:290])
        else:
            buffer.write(
                replace_records(
                    self._sheet1Bytes[218:290],
                    {0x217},
                    sheet_protection_bin(spec.sheet_protection),
                    before=(0x217,),
                )
            )

        last_row_idx = row_idx if row_idx > -1 else 0
        filter_range = self._bin_filter_range(spec, data_rows, stream_width, last_row_idx)
        if filter_range is not None:
            self._write_bin_auto_filter(buffer, filter_range, spec.sort_state, worksheet_index)

        if spec.merge_refs:
            self._write_bin_merge_cells(buffer, spec.merge_refs)

        if spec.cf_rules:
            buffer.write(self._cf_bin_grouped(spec.cf_rules))
        if spec.validations:
            # DVALS follow the conditional formats and precede the hyperlinks.
            buffer.write(validations_bin(spec.validations, self._formula_context()))
        for link_row, link_col, link, rid in hyperlinks:
            buffer.write(build_record(_BRT_HLINK, _hlink_payload(link_row, link_col, link, rid)))

        # Template offsets 290..346 hold BrtPrintOptions + BrtMargins; 346..
        # holds the FRT alternative-content block and BrtEndSheet. BrtDrawing
        # ([MS-XLSB] 2.4.351, record 550) sits between them per the Worksheet
        # ABNF: ... [BrtMargins] [BrtPageSetup] [HEADERFOOTER] [RWBRK] [COLBRK]
        # ... [BrtDrawing] ... [LISTPARTS] ... BrtEndSheet.
        if spec.print_settings is None:
            buffer.write(self._sheet1Bytes[290:346])
        else:
            buffer.write(print_records(spec.print_settings))
        if drawing_rel is not None:
            rel_encoded = drawing_rel.encode("utf-16-le")
            buffer.write(
                build_record(
                    _BRT_DRAWING,
                    struct.pack("<I", len(drawing_rel)) + rel_encoded,
                )
            )
        self._write_bin_table_parts(buffer, table_rel_ids, comment_vml_rid)
        if spec.sparklines:
            # Future-record blocks follow LISTPARTS, before the trailing uid block and BrtEndSheet.
            buffer.write(
                sparklines_bin(
                    spec.sparklines,
                    self._worksheet_data[worksheet_index][0],
                    self._formula_context(),
                )
            )
        if slicer_rel is not None:
            buffer.write(sheet_slicers_bin(slicer_rel))
        if timeline_rel is not None:
            buffer.write(sheet_timelines_bin(timeline_rel))
        # Excel writes the ignored-error block just before the trailing FRT block.
        buffer.write(ignored_errors_bin(spec.ignored_errors))
        buffer.write(self._sheet1Bytes[346:])

    @staticmethod
    def _bin_filter_range(
        spec: SheetSpec,
        data_rows: int,
        stream_width: int,
        last_row_idx: int,
    ) -> tuple[int, int, int, int] | None:
        """The auto-filter range, or None when the sheet has no filter."""
        # The same rule as the XLSX writer: an explicit range always; else a filter
        # when data follows the header, its buttons on the last header row, over
        # the columns that hold a value and down to the last row (array formulas
        # past the data included).
        filter_range = None
        if spec.auto_filter is not False:
            if spec.auto_filter_ref is not None:
                filter_range = parse_cell_range(spec.auto_filter_ref)
            elif data_rows > spec.header_rows and stream_width > 0:
                filter_range = (0, spec.header_rows - 1, stream_width - 1, last_row_idx)
        table_bounds = frozenset(parse_cell_range(table.ref) for table in spec.tables)
        if filter_range in table_bounds:
            # A table brings its own filter: none for the sheet over the same range.
            filter_range = None
        if spec.sort_state is not None and filter_range is None:
            raise ValueError("sort_state needs an auto filter (auto_filter_ref or data with header)")
        return filter_range

    def _write_bin_auto_filter(
        self,
        buffer: io.BytesIO,
        filter_range: tuple[int, int, int, int],
        sort_state: Any,
        worksheet_index: int,
    ) -> None:
        filter_first_col, filter_first_row, filter_last_col, filter_last_row = filter_range
        buffer.write(self._autoFilterStartBytes)
        buffer.write(struct.pack("<I", filter_first_row))
        buffer.write(struct.pack("<I", filter_last_row))
        buffer.write(struct.pack("<I", filter_first_col))
        buffer.write(struct.pack("<I", filter_last_col))
        if sort_state is not None:
            buffer.write(sort_state_records(range_ref(filter_range), sort_state))
        buffer.write(self._autoFilterEndBytes)
        self._filtered_data_list.append(
            FilterData(
                sheet_index=worksheet_index,
                start_column=filter_first_col,
                end_column=filter_last_col,
                start_row=filter_first_row,
                end_row=filter_last_row,
            )
        )

    @staticmethod
    def _write_bin_merge_cells(buffer: io.BytesIO, merge_refs: list[str]) -> None:
        buffer.write(
            build_record(
                _BRT_BEGIN_MERGE_CELLS,
                struct.pack("<I", len(merge_refs)),
            )
        )
        for ref in merge_refs:
            first_col, first_row, last_col, last_row = parse_cell_range(ref)
            buffer.write(
                build_record(
                    _BRT_MERGE_CELL,
                    struct.pack("<IIII", first_row, last_row, first_col, last_col),
                )
            )
        buffer.write(build_record(_BRT_END_MERGE_CELLS, b""))

    def _write_bin_table_parts(
        self,
        buffer: io.BytesIO,
        table_rel_ids: list[str] | None,
        comment_vml_rid: str | None,
    ) -> None:
        if table_rel_ids:
            if comment_vml_rid is not None:
                buffer.write(build_record(0x227, wide_string(comment_vml_rid)))
            buffer.write(self._list_parts_bin(table_rel_ids))
        elif comment_vml_rid is not None:
            buffer.write(build_record(0x227, wide_string(comment_vml_rid)))
