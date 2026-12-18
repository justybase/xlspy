"""Save edits back into a loaded XLSB package."""

from __future__ import annotations
from .._package_handle import PackageHandle
from ._coords import _in_sheet_order

from ..exceptions import UnsupportedFeatureError
from dataclasses import replace
import os
import shutil
import tempfile
from typing import TYPE_CHECKING, Any, cast

from ..refs import parse_cell_range
from . import _props
from ._loaded import _save_hyperlinks, _value_for_save
from ._drawings import check_removals, remember_drawing_objects, remove_drawing_objects, save_chart_edits
from ._pivot_edit import check_pivot_edits, remove_loaded_xlsb_pivots, save_pivot_edits_xlsb
from ._slicer_edit import check_slicer_edits, save_slicer_edits
from ._chartsheets import check_chartsheets
from ._xlsb_chartsheets import add_chartsheets_xlsb
from ._xlsb_drawings import add_drawing_objects
from ._xlsb_tables import plan_tables, sync_tables

if TYPE_CHECKING:
    from ._workbook import Workbook
    from ._worksheet import Worksheet
from ._objects import _object_values, check_unread, object_signatures, remember_pivots, remember_slicers
from ._xlsb_layout import changed_groups, layout_state, patch_layout, save_builtin_names


def _merge_signature(sheet: Worksheet) -> Any:
    return frozenset(str(value) for value in sheet.merged_cells.ranges)


def remember_saved_state(sheet: Worksheet) -> None:
    """Record what the file holds, so that save can tell which parts were edited."""
    sheet._saved_merges = _merge_signature(sheet)
    sheet._saved_object_counts = {
        name: len(_object_values(sheet, name))
        for name in ("charts", "images", "tables", "data_validations", "conditional_formatting")
    }
    sheet._saved_object_signatures = object_signatures(sheet)
    # The loaded table objects, by identity: what save compares the sheet's tables with.
    sheet._saved_table_objects = list(sheet.tables)
    sheet._saved_layout = layout_state(sheet)
    remember_drawing_objects(sheet)
    remember_pivots(sheet)
    remember_slicers(sheet)


def remember_workbook_state(workbook: Workbook) -> None:
    _props.remember(workbook)


def _unsupported_loaded_feature(what: str) -> UnsupportedFeatureError:
    return UnsupportedFeatureError(
        f"{what} cannot be saved into a loaded XLSB workbook yet; "
        "build the workbook with Workbook() and save it as .xlsb instead"
    )


def _is_new(sheet: Worksheet) -> bool:
    return sheet._path is None


def _cf_rule_signature(rule: Any) -> Any:
    """The x14 extension is separate from the base rule's priority."""
    return repr(replace(rule, priority=None))


def _cf_extensions_for_save(sheet: Worksheet) -> dict[int, bytes]:
    """Keep x14 payloads only when their rule and range still match safely."""
    rules = [(item.sqref, rule) for item in sheet.conditional_formatting for rule in item.rules]
    extensions = getattr(sheet, "_cf_extensions", {})
    kept = {}

    for extension_rule, _original, payload in extensions.values():
        original_signature = _cf_rule_signature(extension_rule)
        exact = [(sqref, rule) for sqref, rule in rules if rule is extension_rule]
        if exact:
            sqref, rule = exact[0]
            if sqref != extension_rule.sqref:
                raise UnsupportedFeatureError(
                    "changing the range of an XLSB conditional-format rule with an x14 extension is not supported"
                )
            if _cf_rule_signature(rule) != original_signature:
                raise UnsupportedFeatureError(
                    "changing an XLSB conditional-format rule with an x14 extension is not supported"
                )
            kept[id(rule)] = payload
            continue

        equivalent = [
            (sqref, rule)
            for sqref, rule in rules
            if type(rule) is type(extension_rule)
            and sqref == extension_rule.sqref
            and _cf_rule_signature(rule) == original_signature
        ]
        if len(equivalent) == 1:
            kept[id(equivalent[0][1])] = payload
            continue
        if len(equivalent) > 1:
            raise UnsupportedFeatureError(
                "an XLSB conditional-format x14 extension cannot be mapped unambiguously after editing"
            )

        possible_replacements = [
            rule
            for sqref, rule in rules
            if type(rule) is type(extension_rule)
            and (
                sqref == extension_rule.sqref
                or getattr(rule, "priority", None) == getattr(extension_rule, "priority", None)
            )
        ]
        if possible_replacements:
            raise UnsupportedFeatureError(
                "changing an XLSB conditional-format rule with an x14 extension is not supported"
            )

    return kept


def _reject_unsupported_sheet_edits(sheet: Worksheet) -> None:
    if _is_new(sheet):
        return
    check_removals(sheet)
    for pivot in sheet._pivots:
        if not pivot._is_edited():
            continue
        # Adding/removing value fields is refused (or allowed) by
        # check_pivot_edits, which also runs for XLSX.
        if not pivot.supports_edit:
            raise UnsupportedFeatureError(
                f"pivot {pivot.name!r} cannot be edited: {pivot.unsupported_reason or 'not supported'}"
            )
    saved = sheet._saved_object_signatures or {}
    current = object_signatures(sheet)
    check_unread(
        sheet,
        [
            name
            for name in ("data_validations", "conditional_formatting")
            if (
                current[name] != saved.get(name, ())
                or (
                    name == "conditional_formatting"
                    and current["conditional_formatting_groups"] != saved.get("conditional_formatting_groups", ())
                )
            )
        ],
    )


def _reject_unsupported_edits(workbook: Workbook) -> None:
    """Fail loudly, before anything is written, on edits that cannot be saved yet."""
    styles = cast(Any, workbook._styles)
    if workbook._styles_dirty and not hasattr(styles, "to_bin"):
        raise UnsupportedFeatureError("style changes are not supported when saving a loaded XLSB workbook")
    if styles.is_modified() and not getattr(workbook, "_xlsb_styles_path", None):
        _unsupported_loaded_feature("style changes (the file has no style sheet)")
    for sheet in workbook._sheets:
        _reject_unsupported_sheet_edits(sheet)
    check_pivot_edits(workbook)
    check_slicer_edits(workbook)
    check_chartsheets(workbook)


def _sync_sheet_list(workbook: Workbook, updater: Any) -> None:
    """Remove, rename, add and reorder the package's sheets to match the model."""
    sheets = workbook._sheets
    loaded = [sheet for sheet in sheets if not _is_new(sheet)]
    new = [sheet for sheet in sheets if _is_new(sheet)]
    kept = {sheet._original_title for sheet in loaded}
    renamed: list[Any] = [sheet for sheet in loaded if sheet.title != sheet._original_title]
    renamed.extend(
        chartsheet
        for chartsheet in workbook._chartsheets
        if chartsheet._part is not None and chartsheet.title != chartsheet._original_title
    )
    # Through temporary names, so that sheets can swap titles and a removed
    # sheet's title can be reused by a new sheet without touching its old part.
    taken = {name.casefold() for name in updater.get_sheet_names()}
    taken |= {sheet.title.casefold() for sheet in sheets}
    taken |= {sheet.title.casefold() for sheet in workbook._chartsheets}
    counter = 0

    def take_temp() -> str:
        nonlocal counter
        while True:
            candidate = f"~xlspy{counter}"
            counter += 1
            if candidate.casefold() not in taken:
                taken.add(candidate.casefold())
                return candidate

    temporary: dict[Any, str] = {}
    for sheet in renamed:
        name = take_temp()
        temporary[sheet] = name
        updater.rename_sheet(sheet._original_title, name)
    # Add new sheets before removals: removing the last old sheet first would
    # be refused, and their final titles may still be held by old sheets.
    new_temporary: dict[Any, str] = {}
    for sheet in new:
        name = take_temp()
        new_temporary[sheet] = name
        sheet._path = updater.add_sheet(name)
    for name in list(updater.get_sheet_names()):
        if name in workbook._loaded_worksheet_names and name not in kept:
            updater.remove_sheet(name)
    for sheet, name in temporary.items():
        updater.rename_sheet(name, sheet.title)
    for sheet, name in new_temporary.items():
        updater.rename_sheet(name, sheet.title)
    titles = [sheet.title for sheet in sheets]
    current = updater.get_sheet_names()
    # Sheets the model does not hold (if any) keep their positions.
    order = list(titles)
    for index, name in enumerate(current):
        if name not in titles:
            order.insert(min(index, len(order)), name)
    updater.reorder_sheets(order)
    states = updater.get_sheet_states()
    for sheet in sheets:
        if states.get(sheet.title) != sheet.sheet_state:
            updater.set_sheet_state(sheet.title, sheet.sheet_state)
    active = order.index(titles[min(workbook._active_index, len(titles) - 1)])
    on_chartsheet = current[min(updater.get_active_sheet(), len(current) - 1)] not in titles
    unchanged = workbook._active_index == getattr(workbook, "_loaded_active_index", None)
    if active != updater.get_active_sheet() and not (on_chartsheet and unchanged):
        updater.set_active_sheet(active)


def _save_defined_names(workbook: Workbook, updater: Any, renamed: Any) -> None:
    names = {(item.name, item.formula, item.scope, item.hidden, item.comment) for item in workbook.defined_names}
    previous = getattr(workbook, "_loaded_defined_names", names)
    dirty = bool(getattr(workbook, "_defined_names_dirty", False))
    if names == previous and not dirty:
        return
    handle = PackageHandle(updater)
    valid_scopes = set(handle.sheets)
    previous_pairs = {(name.casefold(), scope) for name, _f, scope, _h, _c in previous}
    kept = []
    for item in workbook.defined_names:
        if item.scope is None:
            kept.append(item)
        elif item.scope in valid_scopes:
            # The sheet may have moved since the name was read; the title is
            # current, the stored localSheetId is not.
            kept.append(replace(item, localSheetId=None))
        elif (item.name.casefold(), item.scope) not in previous_pairs:
            raise KeyError(f"Worksheet not found: {item.scope}")
    current = {(item.name, item.formula, item.scope, item.hidden, item.comment) for item in kept}
    to_remove = []
    for name, _formula, scope, _hidden, _comment in previous - current:
        mapped = renamed.get(scope, scope) if scope is not None else None
        # Names local to a removed sheet went with it.
        if mapped is None or mapped in valid_scopes:
            to_remove.append((name, mapped))
    if to_remove:
        updater.remove_defined_names(to_remove)
    # Only rewrite adds when something changed: previous diff or dirty flag
    # covers bulk inserts that replaced same names.
    if kept and (to_remove or dirty or names != previous):
        updater.set_defined_names(kept)
    workbook._loaded_defined_names = current
    workbook._defined_names_dirty = False


def _save_cells(sheet: Worksheet, updater: Any, everything: bool) -> None:
    updates = {}
    style_ids = {}
    if everything:
        cells = [cell for row in sheet._cells.values() for cell in row.values()]
    else:
        cells = [
            cell
            for cell in (sheet._existing_cell(row, column) for row, column in sorted(sheet._dirty_cells))
            if cell is not None
        ]
    handle = PackageHandle(updater)
    for cell in cells:
        value = _value_for_save(cell, handle.date_1904)
        if everything and value is None and not cell._style_id:
            continue
        updates[cell.coordinate] = value
        style_ids[cell.coordinate] = cell._style_id
    if not everything:
        for ref in _in_sheet_order(sheet._dirty_styles):
            col, row, _, _ = parse_cell_range(ref)
            existing = sheet._existing_cell(row + 1, col + 1)
            if existing is not None:
                style_ids[ref] = existing._style_id
    if updates or style_ids:
        updater.update_cells(sheet.title, updates, styles=style_ids)


def _save_sheet(sheet: Worksheet, updater: Any) -> None:
    new = getattr(sheet, "_saved_layout", None) is None
    # Merges first: a range removed here frees its cells for the updates, and
    # one added here already has had its interior values cleared by the model.
    merges = sheet._merged_cells.ranges
    if merges if new else _merge_signature(sheet) != sheet._saved_merges:
        updater.set_merged_cells(sheet.title, sorted(str(item) for item in merges))
    _save_cells(sheet, updater, new)
    groups = changed_groups(sheet)
    handle = PackageHandle(updater)
    if groups - {"print_names"}:
        path, data = handle.sheet_bin(sheet.title)
        patched = patch_layout(data, sheet, groups)
        if patched != data:
            handle.apply_parts({path: patched})
    save_builtin_names(updater, sheet, groups)
    saved_signatures = sheet._saved_object_signatures or {}
    validations_changed = (
        bool(sheet.data_validations)
        if new
        else object_signatures(sheet)["data_validations"] != saved_signatures.get("data_validations", ())
    )
    if validations_changed:
        updater.set_data_validations(sheet.title, sheet.data_validations)
    current_signatures = object_signatures(sheet)
    formats_changed = (
        bool(sheet.conditional_formatting)
        if new
        else (
            current_signatures["conditional_formatting"] != saved_signatures.get("conditional_formatting", ())
            or current_signatures["conditional_formatting_groups"]
            != saved_signatures.get("conditional_formatting_groups", ())
        )
    )
    if formats_changed:
        kept = _cf_extensions_for_save(sheet)
        updater.set_conditional_formats(
            sheet.title,
            [(item.sqref, item.pivot, item.rules) for item in sheet.conditional_formatting],
            cast(Any, sheet._workbook._styles).dxf_id,
            kept,
        )
        sheet._cf_extensions = {
            id(rule): (rule, repr(rule), payload)
            for rule in sheet.conditional_formatting.all_rules()
            if (payload := kept.get(id(rule))) is not None
        }
    if new:
        links = {
            cell.coordinate: cell._hyperlink
            for row in sheet._cells.values()
            for cell in row.values()
            if cell._hyperlink is not None
        }
        if links:
            updater.set_hyperlinks(sheet.title, links)
    else:
        _save_hyperlinks(updater, sheet, sheet.title)
    comments: dict[str, Any] = {}
    if new:
        comments = {
            cell.coordinate: cell._comment
            for row in sheet._cells.values()
            for cell in row.values()
            if cell._comment is not None
        }
    else:
        for ref in _in_sheet_order(sheet._dirty_comments):
            col, row, _, _ = parse_cell_range(ref)
            cell = sheet._existing_cell(row + 1, col + 1)
            comments[ref] = cell.comment if cell is not None else None
    if comments:
        updater.set_comments(sheet.title, comments)
    threads: dict[str, Any] = {}
    if new:
        threads = dict(sheet._threaded_comments)
    else:
        for ref in _in_sheet_order(sheet._dirty_threaded_comments):
            threads[ref] = sheet._threaded_comments.get(ref)
    if threads:
        updater.set_threaded_comments(sheet.title, threads)


def save_loaded_xlsb(workbook: Workbook, filename: Any) -> None:
    updater = workbook._updater
    if updater is None:
        raise ValueError("this workbook was not loaded from an XLSB package")

    _reject_unsupported_edits(workbook)

    renamed = {sheet._original_title: sheet.title for sheet in workbook._sheets if not _is_new(sheet)}
    renamed.update(
        {
            chartsheet._original_title: chartsheet.title
            for chartsheet in workbook._chartsheets
            if chartsheet._part is not None and chartsheet.title != chartsheet._original_title
        }
    )
    _sync_sheet_list(workbook, updater)
    pivot_clears = remove_loaded_xlsb_pivots(workbook, updater)
    _save_defined_names(workbook, updater, renamed)
    plan = plan_tables(workbook, updater)
    updater.set_pending_tables(plan.catalog, plan.removed)
    try:
        for sheet in workbook._sheets:
            _save_sheet(sheet, updater)
            remove_drawing_objects(updater, sheet)
            save_chart_edits(updater, sheet)
            add_drawing_objects(updater, sheet)
            sync_tables(updater, sheet, plan.added)
    finally:
        updater.set_pending_tables(())
    for sheet_title, clears in pivot_clears.items():
        if clears:
            updater.update_cells(sheet_title, clears)
    save_pivot_edits_xlsb(workbook, updater)
    save_slicer_edits(workbook, updater)
    add_chartsheets_xlsb(updater, workbook)
    states = updater.get_sheet_states()
    for chartsheet in workbook._chartsheets:
        save_chart_edits(updater, chartsheet)
        if states.get(chartsheet.title, "visible") != chartsheet.sheet_state:
            updater.set_sheet_state(chartsheet.title, chartsheet.sheet_state)
    _props.save_properties(updater, workbook)
    # After the sheets: their conditional formats may add differential styles.
    styles = cast(Any, workbook._styles)
    handle = PackageHandle(updater)
    if styles.is_modified():
        handle.package.set(workbook._xlsb_styles_path, styles.to_bin())

    if isinstance(filename, (str, os.PathLike)):
        updater.save(os.fspath(filename))
    else:
        with tempfile.TemporaryDirectory(prefix="xlspy-workbook-") as directory:
            temporary = os.path.join(directory, "workbook.xlsb")
            updater.save(temporary)
            with open(temporary, "rb") as source:
                shutil.copyfileobj(source, filename)

    styles.mark_saved()
    workbook._styles_dirty = False
    for sheet in workbook._sheets:
        sheet._original_title = sheet.title
        sheet._clear_dirty()
        remember_saved_state(sheet)
    for chartsheet in workbook._chartsheets:
        chartsheet._original_title = chartsheet.title
    workbook._loaded_worksheet_names = set(workbook.sheetnames)
    workbook._loaded_active_index = workbook._active_index
