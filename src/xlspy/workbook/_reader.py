"""Load XLSX/XLSM files into the openpyxl-like workbook model."""

from __future__ import annotations
from .._package_handle import PackageHandle

import contextlib
import datetime as _datetime
import functools
import io
import os
import posixpath
import re
import shutil
import tempfile
import weakref
import zipfile
from typing import IO, Any, Literal, NoReturn, overload
from collections.abc import Callable, Iterable, Iterator

from .._untrusted import SafeZipFile
from xml.etree import ElementTree as ET
from ..exceptions import _source_label, reading
from .._safe_xml import fromstring as safe_fromstring, iterparse as safe_iterparse

from .._metadata import MAIN, REL, local_name as _local, qname, read_defined_names
from .._text import xstring_unescape
from ..comments import find_comment_parts, read_comments, rels_path
from ..threaded_comments import find_person_part, find_threaded_part, read_persons, read_threaded_comments
from ..data_validation import DataValidation, OPERATORS, VALIDATION_TYPES
from ..excel_dates import serial_to_datetime
from ..external_links import read_external_links
from ..formulas import ArrayFormula, DataTableFormula, Formula
from ..hyperlinks import Hyperlink
from ..ignored_errors import FLAGS as IGNORED_ERROR_FLAGS, IgnoredError
from ..reader import ExcelReader, _is_xlsb_source, _source_reference
from .._remote import download_remote, is_remote_uri
from ..refs import cell_position, column_label, parse_cell_range
from ..utils.cell import range_boundaries
from ..styles import (
    AboveAverageRule,
    BlanksRule,
    CellIsRule,
    ColorScaleRule,
    DataBarRule,
    DuplicateRule,
    FormatObject,
    FormulaRule,
    IconSetRule,
    TextRule,
    TimePeriodRule,
    TopBottomRule,
)
from ..updater_utils import parse_shared_strings_xml, resolve_zip_target
from ..xlsx_updater import XlsxUpdater
from ._model import (
    AutoFilter,
    BookView,
    Break,
    Cell,
    Chartsheet,
    ColBreak,
    DefinedNameList,
    DocumentProperties,
    FilterColumn,
    NamedStyleList,
    RowBreak,
    Selection,
    SortCondition,
    SortState,
    Table,
    TableColumn,
    TableStyleInfo,
    Workbook,
    Worksheet,
    _coerce_column,
    _coordinate,
    _normalize_range,
)
from ._loaded import _meta_signature, _workbook_meta_signature
from ._objects import mark_objects_saved, note_unread
from ._print import print_settings_for
from ._styles import XlsxStyleTable, _read_color
from ..rich_text import rich_text_from_si, parse_rich_shared_strings
from ._model import CustomProperty, CustomPropertyList
from ._model import Pane
from ..chart_reader import read_drawing, read_chartsheet
from ..pivot_reader import read_pivot_slicers, read_pivots
from ._props import remember as _remember_properties

_NS_DC = "http://purl.org/dc/elements/1.1/"
_NS_DCTERMS = "http://purl.org/dc/terms/"
_NS_CP = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties"


def _element_xml(element: ET.Element) -> str:
    """The XML of one element, without the text that follows it."""
    tail, element.tail = element.tail, None
    try:
        return ET.tostring(element, encoding="unicode")
    finally:
        element.tail = tail


@overload
def _bool_attr(node: ET.Element | None, name: str, default: bool) -> bool: ...


@overload
def _bool_attr(node: ET.Element | None, name: str, default: None = None) -> bool | None: ...


def _bool_attr(node: ET.Element | None, name: str, default: bool | None = None) -> bool | None:
    value = node.get(name) if node is not None else None
    if value is None:
        return default
    return value.lower() not in {"0", "false", "off"}


def _int_attr(node: ET.Element, name: str) -> int | None:
    value = node.get(name)
    return None if value is None else int(value)


def _float_attr(node: ET.Element, name: str) -> float | None:
    """The attribute as a float; None when it is missing or empty."""
    value = node.get(name)
    return float(value) if value else None


# Rows of an XLSX worksheet are loaded by regular expressions when possible
# (workbook/_fast_sheet.py); tests switch this off to compare both paths.
_FAST_SHEET_DATA = True

_Q_C = f"{{{MAIN}}}c"
_Q_F = f"{{{MAIN}}}f"
_Q_V = f"{{{MAIN}}}v"
_Q_IS = f"{{{MAIN}}}is"


@functools.lru_cache(maxsize=1024)
def _date_kind(format_code: str | None) -> str | None:
    """Return ``"date"``, ``"time"`` or ``"duration"`` for a number format."""
    if not format_code or format_code == "General":
        return None
    stripped = re.sub(r'"[^"]*"', "", format_code)
    stripped = re.sub(r"\\.", "", stripped)

    # Keep elapsed-time brackets; drop colours, locales and conditions.
    def keep(match: Any) -> str:
        inner = match.group(0)[1:-1]
        return match.group(0) if re.fullmatch(r"[hmsHMS]+", inner) else ""

    stripped = re.sub(r"\[[^\]]*\]", keep, stripped)
    lower = stripped.lower()
    if re.search(r"\[[hms]+\]", format_code, re.IGNORECASE):
        return "duration"
    has_date = any(char in lower for char in "yd")
    has_time = any(char in lower for char in "hs")
    if has_date:
        return "date"
    if has_time or (":" in lower and "m" in lower):
        return "time"
    return None


def _number_value(number: float, date_kind: str | None, date_1904: bool) -> Any:
    """A numeric cell value: a date/time/duration for a date format, else int or float."""
    if date_kind is not None:
        try:
            if date_kind == "duration":
                return _datetime.timedelta(days=number)
            if date_kind == "time":
                seconds = (number % 1.0) * 86400.0
                whole = int(seconds)
                micros = round((seconds - whole) * 1_000_000)
                return _datetime.time(
                    (whole // 3600) % 24,
                    (whole % 3600) // 60,
                    whole % 60,
                    micros,
                )
            return serial_to_datetime(number, date_1904)
        except (ValueError, OverflowError):
            return number
    return int(number) if number.is_integer() else number


def _read_cell_value(
    cell: ET.Element,
    style: Any,
    *,
    date_1904: bool,
    shared_strings: list[str],
    rich_text: bool = False,
) -> Any:
    kind = cell.get("t", "n")
    if kind == "inlineStr":
        inline = cell.find(_Q_IS)
        if inline is None:
            return None
        if rich_text:
            return rich_text_from_si(inline)
        return xstring_unescape("".join(node.text or "" for node in inline.iter(qname("t"))))
    raw = cell.findtext(_Q_V, "")
    if kind == "s":
        try:
            index = int(raw)
        except ValueError:
            return raw
        return shared_strings[index] if 0 <= index < len(shared_strings) else raw
    if kind == "b":
        return raw == "1"
    if kind == "e":
        return raw
    if kind == "str":
        return xstring_unescape(raw)
    if kind == "d":
        try:
            return _datetime.datetime.fromisoformat(raw) if raw else None
        except ValueError:
            return raw
    if raw == "":
        return None
    try:
        number = float(raw)
    except ValueError:
        return raw
    format_code = style.number_format if style is not None else None
    return _number_value(number, _date_kind(format_code), date_1904)


def _cell_data(
    cell: ET.Element,
    style_table: XlsxStyleTable,
    *,
    data_only: bool,
    date_1904: bool,
    shared: dict[str, tuple[str, str]],
    shared_strings: list[str],
    rich_text: bool = False,
) -> Any:
    style_id = int(cell.get("s", "0") or 0)
    style = style_table.style_at(style_id)
    formula = cell.find(_Q_F)
    if formula is not None and not data_only:
        text = formula.text or ""
        kind = formula.get("t")
        ref = cell.get("r")
        if kind == "array" and (array_ref := formula.get("ref")) is not None:
            # xlspy's own dynamic-array anchors carry the cell metadata marker
            # (cm="1"); they load back as Formula(spill_ref=...), which is how
            # they are written. A plain CSE array is openpyxl's ArrayFormula.
            try:
                if cell.get("cm") is not None:
                    return None, "f", Formula(text, spill_ref=array_ref), style_id
                return None, "f", ArrayFormula(array_ref, text), style_id
            except (TypeError, ValueError):
                pass
        elif kind == "dataTable" and (table_ref := formula.get("ref")) is not None:
            try:
                return (
                    None,
                    "f",
                    DataTableFormula(
                        table_ref,
                        ca=_bool_attr(formula, "ca", False),
                        dt2D=_bool_attr(formula, "dt2D", False),
                        dtr=_bool_attr(formula, "dtr", False),
                        r1=formula.get("r1"),
                        r2=formula.get("r2"),
                        del1=_bool_attr(formula, "del1", False),
                        del2=_bool_attr(formula, "del2", False),
                    ),
                    style_id,
                )
            except (TypeError, ValueError):
                pass
        if kind == "shared":
            sid = formula.get("si", "")
            if text:
                shared[sid] = (ref or "", text)
            elif sid in shared:
                origin, master = shared[sid]
                if ref:
                    from .._xlsx_read import translate_formula

                    text = translate_formula(master, origin, ref)
            else:
                text = ""
        return None, "f", text, style_id
    value = _read_cell_value(
        cell,
        style,
        date_1904=date_1904,
        shared_strings=shared_strings,
        rich_text=rich_text,
    )
    kind = cell.get("t", "n")
    if kind in {"s", "inlineStr", "str"}:
        data_type = "s"
    elif kind == "b":
        data_type = "b"
    elif kind == "e":
        data_type = "e"
    elif kind == "d":
        data_type = "d"
    else:
        data_type = "n"
    return value, data_type, None, style_id


def _read_properties(package: Any) -> DocumentProperties:
    props = DocumentProperties()
    if not package.has("docProps/core.xml"):
        return props
    try:
        root = safe_fromstring(package.get("docProps/core.xml"))
    except ET.ParseError:
        return props
    mapping = {
        f"{{{_NS_DC}}}creator": "creator",
        f"{{{_NS_DC}}}title": "title",
        f"{{{_NS_DC}}}subject": "subject",
        f"{{{_NS_DC}}}description": "description",
        f"{{{_NS_CP}}}keywords": "keywords",
        f"{{{_NS_CP}}}category": "category",
        f"{{{_NS_CP}}}lastModifiedBy": "lastModifiedBy",
        f"{{{_NS_CP}}}revision": "revision",
        f"{{{_NS_CP}}}contentStatus": "contentStatus",
        f"{{{_NS_DC}}}identifier": "identifier",
        f"{{{_NS_DC}}}language": "language",
        f"{{{_NS_CP}}}version": "version",
        f"{{{_NS_CP}}}lastPrinted": "lastPrinted",
    }
    for node in root:
        attr = mapping.get(node.tag)
        if attr is not None and node.text is not None:
            setattr(props, attr, node.text)
    for optional_node, attr in (
        (root.find(f"{{{_NS_DCTERMS}}}created"), "created"),
        (root.find(f"{{{_NS_DCTERMS}}}modified"), "modified"),
        (root.find(f"{{{_NS_CP}}}lastPrinted"), "lastPrinted"),
    ):
        if optional_node is not None and optional_node.text:
            try:
                text = optional_node.text.replace("Z", "+00:00")
                value = _datetime.datetime.fromisoformat(text)
                if value.tzinfo is not None:
                    value = value.replace(tzinfo=None)
                setattr(props, attr, value)
            except ValueError:
                pass
    return props


_NS_CUSTOM = "http://schemas.openxmlformats.org/officeDocument/2006/custom-properties"


def _read_custom_properties(package: Any) -> Any:

    result = CustomPropertyList()
    if not package.has("docProps/custom.xml"):
        return result
    try:
        root = safe_fromstring(package.get("docProps/custom.xml"))
    except ET.ParseError:
        return result
    for node in root.findall(f"{{{_NS_CUSTOM}}}property"):
        name = node.get("name")
        if not name or len(node) == 0:
            continue
        value_node = node[0]
        kind = _local(value_node.tag)
        text = value_node.text or ""
        try:
            if kind in {"i1", "i2", "i4", "i8", "int", "uint"}:
                value: Any = int(text)
            elif kind in {"r4", "r8", "decimal"}:
                value = float(text)
            elif kind == "bool":
                value = text.lower() in {"1", "true"}
            elif kind == "filetime":
                value = _datetime.datetime.fromisoformat(text.replace("Z", "+00:00"))
            else:
                value = text
        except ValueError:
            value = text
        result.append(CustomProperty(name, value))
    return result


def _read_workbook_metadata(workbook: Workbook, root: ET.Element, package: Any) -> None:
    _read_workbook_security(workbook, root)
    _read_workbook_calculation(workbook, root)
    views = _read_book_views(root)
    if views:
        workbook.views = views
    workbook.custom_doc_props = _read_custom_properties(package)
    workbook.external_links = read_external_links(package, binary=False)


def _read_workbook_security(workbook: Workbook, root: ET.Element) -> None:
    security = workbook.security
    protection = root.find(f"{{{MAIN}}}workbookProtection")
    if protection is None:
        return
    for name in ("lockStructure", "lockWindows", "lockRevision"):
        if protection.get(name) is not None:
            setattr(security, name, _bool_attr(protection, name, None))
    for name in (
        "workbookPassword",
        "revisionsPassword",
        "workbookAlgorithmName",
        "workbookHashValue",
        "workbookSaltValue",
        "revisionsAlgorithmName",
        "revisionsHashValue",
        "revisionsSaltValue",
    ):
        if protection.get(name) is not None:
            setattr(security, name, protection.get(name))
    for name in ("workbookSpinCount", "revisionsSpinCount"):
        spin_count = protection.get(name)
        if spin_count is not None:
            setattr(security, name, int(spin_count))


def _read_workbook_calculation(workbook: Workbook, root: ET.Element) -> None:
    calculation = workbook.calculation
    calc = root.find(f"{{{MAIN}}}calcPr")
    if calc is None:
        return
    for name in ("calcId", "iterateCount", "concurrentManualCount"):
        raw = calc.get(name)
        if raw is not None:
            setattr(calculation, name, int(raw))
    for name in (
        "fullCalcOnLoad",
        "iterate",
        "fullPrecision",
        "calcCompleted",
        "calcOnSave",
        "concurrentCalc",
        "forceFullCalc",
    ):
        if calc.get(name) is not None:
            setattr(calculation, name, _bool_attr(calc, name, None))
    iterate_delta = calc.get("iterateDelta")
    if iterate_delta is not None:
        calculation.iterateDelta = float(iterate_delta)
    for name in ("calcMode", "refMode"):
        if calc.get(name) is not None:
            setattr(calculation, name, calc.get(name))


def _read_book_views(root: ET.Element) -> list[Any]:
    views = []
    for node in root.findall(f"{{{MAIN}}}bookViews/{{{MAIN}}}workbookView"):
        view = BookView()
        visibility = node.get("visibility")
        if visibility is not None:
            view.visibility = visibility
        for name in (
            "minimized",
            "showHorizontalScroll",
            "showVerticalScroll",
            "showSheetTabs",
            "autoFilterDateGrouping",
        ):
            if node.get(name) is not None:
                setattr(view, name, _bool_attr(node, name, None))
        for name in (
            "xWindow",
            "yWindow",
            "windowWidth",
            "windowHeight",
            "tabRatio",
            "firstSheet",
            "activeTab",
        ):
            if (value := node.get(name)) is not None:
                setattr(view, name, int(value))
        views.append(view)
    return views


def _read_sheet_relationships(package: Any, sheet_path: str) -> dict[str, tuple[str, str | None, str]]:
    path = rels_path(sheet_path)
    if not package.has(path):
        return {}
    root = safe_fromstring(package.get(path))
    result = {}
    for node in root:
        rid = node.get("Id")
        target = node.get("Target")
        if rid and target:
            result[rid] = (target, node.get("TargetMode"), node.get("Type", ""))
    return result


def _read_page_setup(sheet: Worksheet, node: ET.Element) -> None:
    """Read every ``<pageSetup>`` attribute into the model."""
    setup = sheet.page_setup
    if node.get("orientation") in ("portrait", "landscape"):
        setup.orientation = node.get("orientation")

    def number(name: str, low: float, high: float) -> Any:
        raw = node.get(name)
        if raw is None:
            return None
        try:
            value = int(raw)
        except (TypeError, ValueError):
            return None
        return value if low <= value <= high else None

    setup.paperSize = number("paperSize", 1, 255)
    setup.scale = number("scale", 10, 400)
    setup.fitToWidth = number("fitToWidth", 0, 32767)
    setup.fitToHeight = number("fitToHeight", 0, 32767)
    setup.firstPageNumber = number("firstPageNumber", 0, 32767)
    setup.horizontalDpi = number("horizontalDpi", 0, 100000)
    setup.verticalDpi = number("verticalDpi", 0, 100000)
    setup.copies = number("copies", 0, 32767)
    setup.useFirstPageNumber = _bool_attr(node, "useFirstPageNumber", None)
    setup.usePrinterDefaults = _bool_attr(node, "usePrinterDefaults", None)
    setup.blackAndWhite = _bool_attr(node, "blackAndWhite", None)
    setup.draft = _bool_attr(node, "draft", None)
    setup.paperHeight = node.get("paperHeight")
    setup.paperWidth = node.get("paperWidth")
    setup.pageOrder = node.get("pageOrder")
    setup.cellComments = node.get("cellComments")
    setup.errors = node.get("errors")


_OXML_VALIDATION_TYPES = {value: key for key, value in VALIDATION_TYPES.items()}
_OXML_OPERATORS = {value: key for key, value in OPERATORS.items()}


def _read_data_validations(sheet: Worksheet, node: ET.Element) -> None:
    for child in node.findall(qname("dataValidation")):
        formula1 = child.findtext(qname("formula1"))
        if formula1 is None:
            note_unread(sheet, "data_validations")
            continue
        kind = _OXML_VALIDATION_TYPES.get(child.get("type", "custom"), "custom")
        raw_operator = child.get("operator")
        operator = _OXML_OPERATORS.get(raw_operator) if raw_operator is not None else None
        prompt = child.get("prompt")
        error = child.get("error")
        show_input = _bool_attr(child, "showInputMessage", False)
        show_error = _bool_attr(child, "showErrorMessage", False)
        try:
            rule = DataValidation(
                type=kind,
                sqref=child.get("sqref", "A1"),
                formula1=formula1,
                formula2=child.findtext(qname("formula2")),
                operator=operator,
                allow_blank=_bool_attr(child, "allowBlank", True),
                show_dropdown=not _bool_attr(child, "showDropDown", False),
                # openpyxl stores text even when its display flag is off; the
                # constructor rejects that combination, so set it back after.
                show_input_message=show_input or bool(prompt),
                prompt_title=child.get("promptTitle"),
                prompt=prompt,
                show_error_message=show_error or bool(error),
                error_title=child.get("errorTitle"),
                error=error,
                error_style=child.get("errorStyle", "stop"),
                ime_mode=child.get("imeMode"),
            )
        except (TypeError, ValueError):
            note_unread(sheet, "data_validations")
            continue
        if prompt and not show_input:
            object.__setattr__(rule, "show_input_message", False)
        if error and not show_error:
            object.__setattr__(rule, "show_error_message", False)
        sheet._data_validations.append(rule)


def _parse_table(xml: bytes) -> Table:
    root = safe_fromstring(xml)
    attrs = root.attrib
    table = Table(
        id=int(attrs.get("id", "1") or 1),
        displayName=attrs.get("displayName"),
        ref=attrs.get("ref"),
        name=attrs.get("name"),
        comment=attrs.get("comment"),
        tableType=attrs.get("tableType"),
        headerRowCount=int(attrs.get("headerRowCount", "1") or 1),
        insertRow=_bool_attr(root, "insertRow", None),
        insertRowShift=_bool_attr(root, "insertRowShift", None),
        totalsRowCount=(int(attrs["totalsRowCount"]) if attrs.get("totalsRowCount") is not None else None),
        totalsRowShown=_bool_attr(root, "totalsRowShown", None),
        published=_bool_attr(root, "published", None),
    )
    columns = root.find(qname("tableColumns"))
    if columns is not None:
        for node in columns.findall(qname("tableColumn")):
            identifier = node.get("id")
            table.tableColumns.append(
                TableColumn(
                    id=int(identifier) if identifier is not None else None,
                    name=node.get("name"),
                    totalsRowFunction=node.get("totalsRowFunction"),
                    totalsRowLabel=node.get("totalsRowLabel"),
                    calculatedColumnFormula=node.findtext(qname("calculatedColumnFormula")),
                    totalsRowFormula=node.findtext(qname("totalsRowFormula")),
                )
            )
    style = root.find(qname("tableStyleInfo"))
    if style is not None:
        table.tableStyleInfo = TableStyleInfo(
            name=style.get("name"),
            showFirstColumn=_bool_attr(style, "showFirstColumn", None),
            showLastColumn=_bool_attr(style, "showLastColumn", None),
            showRowStripes=_bool_attr(style, "showRowStripes", None),
            showColumnStripes=_bool_attr(style, "showColumnStripes", None),
        )
    auto_filter = root.find(qname("autoFilter"))
    if auto_filter is not None:
        table.autoFilter = AutoFilter(auto_filter.get("ref"))
    return table


def _read_table_parts(sheet: Worksheet, package: Any, sheet_path: str, relationships: Any, table_parts: Any) -> None:
    for rid in table_parts:
        target, _mode, _kind = relationships.get(rid, (None, None, ""))
        if not target:
            continue
        part = resolve_zip_target(target, posixpath.dirname(sheet_path))
        if not package.has(part):
            continue
        try:
            sheet._tables.append(_parse_table(package.get(part)))
        except (ET.ParseError, TypeError, ValueError):
            continue


def _cfvo(node: ET.Element) -> FormatObject:
    kind = node.get("type", "num")
    value: Any = node.get("val")
    if value is not None and kind in ("num", "percent", "percentile"):
        # A number, as openpyxl reads it; anything else is a formula.
        try:
            number = float(value)
        except ValueError:
            pass
        else:
            value = int(number) if number.is_integer() else number
    return FormatObject(kind, value)


def _cf_rule(sqref: str, node: ET.Element, style_table: Any) -> Any:
    rule_type = node.get("type")
    priority = int(node.get("priority", "1") or 1)
    stop = _bool_attr(node, "stopIfTrue", None)
    dxf_id = node.get("dxfId")
    dxf = style_table.dxf_at(int(dxf_id)) if dxf_id is not None else None
    formulas = [item.text or "" for item in node.findall(qname("formula"))]

    if rule_type == "cellIs":
        operator = node.get("operator", "equal")
        return CellIsRule(sqref, operator, formulas, dxf, stop, priority)
    if rule_type == "expression":
        return FormulaRule(sqref, formulas, dxf, stop, priority)
    if rule_type == "colorScale":
        return _read_color_scale_rule(sqref, node, priority)
    if rule_type == "dataBar":
        return _read_data_bar_rule(sqref, node, priority)
    if rule_type == "iconSet":
        return _read_icon_set_rule(sqref, node, stop, priority)
    if rule_type == "top10":
        return _read_top10_rule(sqref, node, dxf, stop, priority)
    if rule_type == "aboveAverage":
        return _read_above_average_rule(sqref, node, dxf, stop, priority)
    if rule_type in {"containsText", "notContains", "beginsWith", "endsWith"}:
        operator = "contains" if rule_type == "containsText" else rule_type
        return TextRule(sqref, operator, node.get("text", ""), dxf, stop, priority)
    if rule_type in {"duplicateValues", "uniqueValues"}:
        return DuplicateRule(sqref, unique=rule_type == "uniqueValues", dxf=dxf, stop_if_true=stop, priority=priority)
    if rule_type == "timePeriod":
        return TimePeriodRule(sqref, node.get("timePeriod", "today"), dxf, stop, priority)
    if rule_type in {"containsBlanks", "notContainsBlanks", "containsErrors", "notContainsErrors"}:
        kind = {
            "containsBlanks": "blanks",
            "notContainsBlanks": "no_blanks",
            "containsErrors": "errors",
            "notContainsErrors": "no_errors",
        }[rule_type]
        return BlanksRule(sqref, kind, dxf, stop, priority)
    return None


def _read_color_scale_rule(sqref: str, node: ET.Element, priority: int) -> Any:
    scale = node.find(qname("colorScale"))
    if scale is None:
        return None
    cfvos = [_cfvo(item) for item in scale.findall(qname("cfvo"))]
    colors = [_read_color(item) for item in scale.findall(qname("color"))]
    solid: list[Any] = [color for color in colors if color is not None]
    if len(cfvos) < 2 or len(solid) != len(colors):
        return None
    if len(cfvos) == 2:
        return ColorScaleRule(sqref, cfvos[0], None, cfvos[1], solid, priority)
    return ColorScaleRule(sqref, cfvos[0], cfvos[1], cfvos[2], solid, priority)


def _read_data_bar_rule(sqref: str, node: ET.Element, priority: int) -> Any:
    bar = node.find(qname("dataBar"))
    if bar is None:
        return None
    cfvos = [_cfvo(item) for item in bar.findall(qname("cfvo"))]
    color = _read_color(bar.find(qname("color")))
    if len(cfvos) < 2 or color is None:
        return None
    raw_min = bar.get("minLength")
    raw_max = bar.get("maxLength")
    return DataBarRule(
        sqref,
        cfvos[0],
        cfvos[1],
        color,
        show_value=_bool_attr(bar, "showValue", None),
        min_length=int(raw_min) if raw_min is not None else None,
        max_length=int(raw_max) if raw_max is not None else None,
        priority=priority,
    )


def _read_icon_set_values(cfvos: Any) -> list[Any]:
    values: list[Any] = []
    for item in cfvos:
        value: Any = item.value  # a number, a formula, or None
        try:
            values.append(float(value))
        except (TypeError, ValueError):
            values.append(value)
    return values


def _read_icon_set_rule(sqref: str, node: ET.Element, stop: Any, priority: int) -> Any:
    icon_set = node.find(qname("iconSet"))
    if icon_set is None:
        return None
    cfvos = [_cfvo(item) for item in icon_set.findall(qname("cfvo"))]
    values = _read_icon_set_values(cfvos)
    if not values:
        return None
    return IconSetRule(
        sqref,
        icon_set.get("iconSet", "3TrafficLights1"),
        values,
        cfvo_type=cfvos[0].type if cfvos else "percent",
        show_value=_bool_attr(icon_set, "showValue", None),
        percent=_bool_attr(icon_set, "percent", None),
        reverse=_bool_attr(icon_set, "reverse", None),
        stop_if_true=stop,
        priority=priority,
    )


def _read_top10_rule(sqref: str, node: ET.Element, dxf: Any, stop: Any, priority: int) -> Any:
    return TopBottomRule(
        sqref,
        rank=int(node.get("rank", "10") or 10),
        percent=bool(_bool_attr(node, "percent", False)),
        bottom=bool(_bool_attr(node, "bottom", False)),
        dxf=dxf,
        stop_if_true=stop,
        priority=priority,
    )


def _read_above_average_rule(sqref: str, node: ET.Element, dxf: Any, stop: Any, priority: int) -> Any:
    std_dev = node.get("stdDev")
    return AboveAverageRule(
        sqref,
        below=bool(_bool_attr(node, "below", False)),
        equal_average=bool(_bool_attr(node, "equalAverage", False)),
        std_dev=int(std_dev) if std_dev is not None else None,
        dxf=dxf,
        stop_if_true=stop,
        priority=priority,
    )


def _read_conditional_formatting(sheet: Worksheet, node: ET.Element, style_table: Any) -> None:
    sqref = node.get("sqref")
    if not sqref:
        return
    for child in node.findall(qname("cfRule")):
        try:
            rule = _cf_rule(sqref, child, style_table)
        except (TypeError, ValueError):
            rule = None
        if rule is None:
            note_unread(sheet, "conditional_formatting")
        else:
            sheet._conditional_formats.add(sqref, rule)


_PRINT_NAME_PART = re.compile(r"(?:'(?:[^']|'')*'|[^,'!]+)!([^,]+)")


def _read_print_names(sheet: Worksheet, names: dict[str, str]) -> None:
    """Print area and print titles from the sheet's local defined names."""
    area = names.get("_xlnm.Print_Area")
    if area:
        parts = [part.replace("$", "") for part in _PRINT_NAME_PART.findall(area)]
        try:
            for part in parts:
                parse_cell_range(part)
        except ValueError:
            parts = []
        if parts:
            sheet.print_area = ",".join(parts)
    titles = names.get("_xlnm.Print_Titles")
    for part in _PRINT_NAME_PART.findall(titles or ""):
        part = part.replace("$", "")
        if re.fullmatch(r"\d+:\d+", part):
            sheet.print_title_rows = part
        elif re.fullmatch(r"[A-Za-z]{1,3}:[A-Za-z]{1,3}", part):
            sheet.print_title_cols = part.upper()


def _apply_row_attributes(sheet: Worksheet, row_number: int, attrs: Any) -> None:
    """Row height, visibility, outline and style from a ``<row>`` element's attributes."""
    # A group's summary row carries collapsed="1" alone; it has to
    # be loaded too, or saving row metadata would drop the flag.
    if not ("ht" in attrs or "hidden" in attrs or "outlineLevel" in attrs or "collapsed" in attrs):
        return
    dimension = sheet.row_dimensions[row_number]
    if "ht" in attrs:
        dimension.height = float(attrs["ht"])
    dimension.hidden = attrs.get("hidden", "0").lower() in {"1", "true"}
    dimension.outlineLevel = int(attrs.get("outlineLevel", "0") or 0)
    dimension.collapsed = attrs.get("collapsed", "0").lower() in {"1", "true"}
    best_fit = attrs.get("bestFit")
    dimension.bestFit = None if best_fit is None else best_fit.lower() not in {"0", "false", "off"}
    if attrs.get("s") is not None:
        dimension.style = int(attrs["s"])


def _load_row(
    sheet: Worksheet,
    node: ET.Element,
    next_row: int,
    style_table: XlsxStyleTable,
    *,
    data_only: bool,
    date_1904: bool,
    shared: Any,
    shared_strings: list[str],
    rich_text: bool,
) -> Any:
    """Load one ``<row>`` element into the sheet; return ``(row, max_row, max_column)``."""
    row_number = int(node.get("r", next_row) or next_row)
    max_row = 0  # A row without cells has no place in the sheet's size, as in XLSB.
    max_column = 0
    _apply_row_attributes(sheet, row_number, node.attrib)
    next_column = 0
    for cell in node:
        if cell.tag != _Q_C:
            continue
        ref = cell.get("r")
        if ref:
            col, row = cell_position(ref)
        else:
            col, row = next_column, row_number - 1
        next_column = col + 1
        value, data_type, formula_text, style_id = _cell_data(
            cell,
            style_table,
            data_only=data_only,
            date_1904=date_1904,
            shared=shared,
            shared_strings=shared_strings,
            rich_text=rich_text,
        )
        if value is None and formula_text is None and style_id == 0:
            continue
        sheet._set_cell_raw(
            row + 1,
            col + 1,
            value,
            style_id=style_id,
            data_type=data_type,
            formula_text=formula_text,
        )
        max_row = max(max_row, row + 1)
        max_column = max(max_column, col + 1)
    return row_number, max_row, max_column


def _read_auto_filter(sheet: Worksheet, node: ET.Element) -> None:
    ref = node.get("ref")
    filter_ = AutoFilter(_normalize_range(ref) if ref else None)
    for child in node.findall(qname("filterColumn")):
        column = FilterColumn(
            colId=int(child.get("colId", "0") or 0),
            hiddenButton=_bool_attr(child, "hiddenButton", False),
            showButton=_bool_attr(child, "showButton", True),
        )
        filters = child.find(qname("filters"))
        if filters is not None:
            column.vals = [value for item in filters.findall(qname("filter")) if (value := item.get("val")) is not None]
            column.blank = _bool_attr(filters, "blank", False)
        # Any other criterion is kept verbatim: the model does not interpret it.
        column.criteria = [_element_xml(item) for item in child if item.tag != qname("filters")]
        filter_.filterColumn.append(column)
    sort = node.find(qname("sortState"))
    if sort is not None:
        state = SortState(
            ref=sort.get("ref"),
            columnSort=_bool_attr(sort, "columnSort", None),
            caseSensitive=_bool_attr(sort, "caseSensitive", None),
            sortMethod=sort.get("sortMethod"),
        )
        for condition in sort.findall(qname("sortCondition")):
            dxf_id = condition.get("dxfId")
            state.sortCondition.append(
                SortCondition(
                    ref=condition.get("ref"),
                    descending=_bool_attr(condition, "descending", None),
                    sortBy=condition.get("sortBy"),
                    customList=condition.get("customList"),
                    dxfId=int(dxf_id) if dxf_id is not None else None,
                    iconSet=condition.get("iconSet"),
                    iconId=_int_attr(condition, "iconId"),
                )
            )
        filter_.sortState = state
    sheet._auto_filter = filter_


def _read_sheet_pr(sheet: Worksheet, node: ET.Element) -> None:
    props = sheet.sheet_properties
    tab = node.find(qname("tabColor"))
    if tab is not None:
        try:
            props.tabColor = _read_color(tab)
        except (TypeError, ValueError):
            pass
    for attr, field in (
        ("codeName", "codeName"),
        ("filterMode", "filterMode"),
        ("published", "published"),
        ("syncHorizontal", "syncHorizontal"),
        ("syncRef", "syncRef"),
        ("syncVertical", "syncVertical"),
        ("transitionEvaluation", "transitionEvaluation"),
        ("transitionEntry", "transitionEntry"),
        ("enableFormatConditionsCalculation", "enableFormatConditionsCalculation"),
    ):
        if node.get(attr) is not None:
            value = node.get(attr)
            setattr(props, field, value if field in {"codeName", "syncRef"} else _bool_attr(node, attr, None))
    outline = node.find(qname("outlinePr"))
    if outline is not None:
        for name in ("applyStyles", "summaryBelow", "summaryRight", "showOutlineSymbols"):
            setattr(props.outlinePr, name, _bool_attr(outline, name, None))
    setup = node.find(qname("pageSetUpPr"))
    if setup is not None:
        props.pageSetUpPr.fitToPage = _bool_attr(setup, "fitToPage", None)
        if hasattr(props.pageSetUpPr, "autoPageBreaks"):
            props.pageSetUpPr.autoPageBreaks = _bool_attr(setup, "autoPageBreaks", None)


def _read_sheet_format(sheet: Worksheet, node: ET.Element) -> None:
    fmt = sheet.sheet_format
    for name in ("baseColWidth", "outlineLevelRow", "outlineLevelCol"):
        if (value := node.get(name)) is not None:
            setattr(fmt, name, int(value))
    for name in ("defaultColWidth", "defaultRowHeight"):
        if (value := node.get(name)) is not None:
            setattr(fmt, name, float(value))
    for name in ("customHeight", "zeroHeight", "thickTop", "thickBottom"):
        if node.get(name) is not None:
            setattr(fmt, name, _bool_attr(node, name, None))


def _read_print_options(sheet: Worksheet, node: ET.Element) -> None:
    options = sheet.print_options
    for name in ("horizontalCentered", "verticalCentered", "headings", "gridLines", "gridLinesSet"):
        if node.get(name) is not None:
            setattr(options, name, _bool_attr(node, name, None))


def _read_header_footer_flags(sheet: Worksheet, node: ET.Element) -> None:
    footer = sheet.HeaderFooter
    for name in ("differentFirst", "differentOddEven", "scaleWithDoc", "alignWithMargins"):
        if node.get(name) is not None:
            setattr(footer, name, _bool_attr(node, name, None))


def _read_sheet_view(sheet: Worksheet, node: ET.Element) -> None:
    view = sheet._sheet_view
    for name in (
        "showFormulas",
        "showGridLines",
        "showRowColHeaders",
        "showZeros",
        "rightToLeft",
        "tabSelected",
        "showRuler",
        "showOutlineSymbols",
        "defaultGridColor",
        "showWhiteSpace",
        "windowProtection",
    ):
        if node.get(name) is not None:
            setattr(view, name, _bool_attr(node, name, None))
    view.view = node.get("view")
    view.topLeftCell = node.get("topLeftCell")
    for name in (
        "colorId",
        "zoomScale",
        "zoomScaleNormal",
        "zoomScaleSheetLayoutView",
        "zoomScalePageLayoutView",
        "workbookViewId",
    ):
        if (value := node.get(name)) is not None:
            setattr(view, name, int(value))


def _read_pane(sheet: Worksheet, node: ET.Element) -> None:
    pane = Pane(
        xSplit=_float_attr(node, "xSplit"),
        ySplit=_float_attr(node, "ySplit"),
        topLeftCell=node.get("topLeftCell"),
        activePane=node.get("activePane", "topLeft"),
        state=node.get("state", "split"),
    )
    sheet._sheet_view.pane = pane
    if pane.state == "frozen" and pane.topLeftCell:
        sheet._freeze_panes = pane.topLeftCell


def _read_selection(sheet: Worksheet, node: ET.Element) -> None:
    sheet._sheet_view.selection.append(
        Selection(
            pane=node.get("pane"),
            activeCell=node.get("activeCell", "A1"),
            activeCellId=_int_attr(node, "activeCellId"),
            sqref=node.get("sqref", "A1"),
        )
    )


def _read_columns(sheet: Worksheet, node: ET.Element) -> None:
    for col in node.findall(qname("col")):
        minimum = int(col.get("min", "1"))
        maximum = int(col.get("max", str(minimum)))
        width = col.get("width")
        hidden = col.get("hidden", "0").lower() in {"1", "true"}
        outline = int(col.get("outlineLevel", "0") or 0)
        collapsed = col.get("collapsed", "0").lower() in {"1", "true"}
        for index in range(minimum, maximum + 1):
            dimension = sheet.column_dimensions[column_label(index - 1)]
            dimension.min = minimum
            dimension.max = maximum
            if width is not None:
                dimension.width = float(width)
            dimension.hidden = hidden
            dimension.outlineLevel = outline
            dimension.collapsed = collapsed
            dimension.bestFit = _bool_attr(col, "bestFit", None)
            dimension.autoSize = _bool_attr(col, "autoSize", None)
            if (style := col.get("style")) is not None:
                dimension.style = int(style)


def _read_ignored_errors(sheet: Worksheet, node: ET.Element) -> None:
    for item in node.findall(qname("ignoredError")):
        sqref = item.get("sqref")
        if not sqref:
            continue
        try:
            sheet.ignored_errors.append(
                IgnoredError(
                    sqref,
                    **{name: _bool_attr(item, name, None) for name in IGNORED_ERROR_FLAGS},
                )
            )
        except ValueError:
            continue  # a range this library cannot parse; the check stays as saved


def _read_row_breaks(sheet: Worksheet, node: ET.Element) -> None:
    sheet.row_breaks = RowBreak(
        [
            Break(
                id=int(item.get("id", "0") or 0),
                min=int(item.get("min", "0") or 0),
                max=int(item.get("max", "16383") or 16383),
                man=_bool_attr(item, "man", True),
                pt=_int_attr(item, "pt"),
            )
            for item in node.findall(qname("brk"))
        ]
    )


def _read_col_breaks(sheet: Worksheet, node: ET.Element) -> None:
    sheet.col_breaks = ColBreak(
        [
            Break(
                id=int(item.get("id", "0") or 0),
                min=int(item.get("min", "0") or 0),
                max=int(item.get("max", "1048575") or 1048575),
                man=_bool_attr(item, "man", True),
                pt=_int_attr(item, "pt"),
            )
            for item in node.findall(qname("brk"))
        ]
    )


def _read_sheet_protection(sheet: Worksheet, node: ET.Element) -> None:
    protection = sheet.protection
    for name in (
        "sheet",
        "objects",
        "scenarios",
        "formatCells",
        "formatRows",
        "formatColumns",
        "insertColumns",
        "insertRows",
        "insertHyperlinks",
        "deleteColumns",
        "deleteRows",
        "selectLockedCells",
        "sort",
        "autoFilter",
        "pivotTables",
        "selectUnlockedCells",
    ):
        if node.get(name) is not None:
            setattr(protection, name, _bool_attr(node, name, None))
    protection.set_password(node.get("password"), already_hashed=True)
    protection.algorithmName = node.get("algorithmName")
    protection.saltValue = node.get("saltValue")
    protection.hashValue = node.get("hashValue")
    if (spin_count := node.get("spinCount")) is not None:
        protection.spinCount = int(spin_count)
    sheet._original_protection_hash = (
        protection.algorithmName,
        protection.saltValue,
        protection.hashValue,
        protection.spinCount,
    )


def _read_page_margins(sheet: Worksheet, node: ET.Element) -> None:
    for name in ("left", "right", "top", "bottom", "header", "footer"):
        value = node.get(name)
        if value is not None:
            setattr(sheet.page_margins, name, float(value))


def _settle_bounds(sheet: Worksheet, max_row: int, max_column: int) -> None:
    """Set the sheet's size from the rows read, the dimension ref and the merged
    ranges; a sheet with any content is at least one cell."""
    sheet._max_row = max_row or sheet._max_row
    sheet._max_column = max_column or sheet._max_column
    for merged in sheet.merged_cells.ranges:
        _, _, c2, r2 = parse_cell_range(merged)
        sheet._max_row = max(sheet._max_row, r2 + 1)
        sheet._max_column = max(sheet._max_column, c2 + 1)
    if sheet._max_row or sheet._max_column:
        sheet._max_row = max(sheet._max_row, 1)
        sheet._max_column = max(sheet._max_column, 1)


def _attach_hyperlinks(sheet: Worksheet, hyperlinks: list[dict], rels: dict) -> None:
    """Give each linked cell its Hyperlink: an external target from the sheet
    relationships, else the in-workbook location. Unreadable refs are skipped."""
    for attrs in hyperlinks:
        ref = attrs.get("ref")
        if not ref:
            continue
        rid = attrs.get(f"{{{REL}}}id")
        location = attrs.get("location")
        target: str | None = None
        if rid and rid in rels:
            raw_target, mode, _kind = rels[rid]
            if mode == "External":
                target = raw_target
        if target is None and location:
            target = "#" + location
        if target is None:
            continue
        try:
            col, row, _, _ = parse_cell_range(ref.split()[0])
            cell = sheet._existing_cell(row + 1, col + 1)
            if cell is None:
                cell = sheet._set_cell_raw(row + 1, col + 1, None)
            cell._hyperlink = Hyperlink(
                target,
                text=attrs.get("display"),
                tooltip=attrs.get("tooltip"),
            )
        except (TypeError, ValueError):
            continue


def _attach_comments(sheet: Worksheet, package: Any, sheet_path: str) -> None:
    """Give each commented cell its classic note, stored in a sibling comments part."""
    try:
        _, _, parts = find_comment_parts(package.get, package.names(), sheet_path)
        if "comments" in parts:
            for ref, comment in read_comments(package.get(parts["comments"][0])).items():
                col, row, _, _ = parse_cell_range(ref)
                cell = sheet._existing_cell(row + 1, col + 1)
                if cell is None:
                    cell = sheet._set_cell_raw(row + 1, col + 1, None)
                cell._comment = comment
    except (KeyError, ValueError, ET.ParseError):
        pass


def _attach_threaded_comments(sheet: Worksheet, package: Any, sheet_path: str) -> None:
    """Read the sheet's Excel 365 conversations and the workbook's people."""
    try:
        names = package.names()
        part = find_threaded_part(package.get, names, sheet_path)
        if part is None:
            return
        workbook_part = "xl/workbook.xml" if "xl/workbook.xml" in names else "xl/workbook.bin"
        people_part = find_person_part(package.get, names, workbook_part)
        people = read_persons(package.get(people_part[0])) if people_part is not None else {}
        sheet._threaded_comments = read_threaded_comments(package.get(part[0]), people)
    except (KeyError, ValueError, ET.ParseError):
        pass


# The readers of the worksheet elements that need nothing but the sheet, by local tag.
_ELEMENT_READERS: dict[str, Callable[[Worksheet, ET.Element], None]] = {
    "autoFilter": _read_auto_filter,
    "sheetPr": _read_sheet_pr,
    "sheetFormatPr": _read_sheet_format,
    "pageSetup": _read_page_setup,
    "printOptions": _read_print_options,
    "headerFooter": _read_header_footer_flags,
    "sheetView": _read_sheet_view,
    "pane": _read_pane,
    "selection": _read_selection,
    "cols": _read_columns,
    "ignoredErrors": _read_ignored_errors,
    "rowBreaks": _read_row_breaks,
    "colBreaks": _read_col_breaks,
    "dataValidations": _read_data_validations,
    "sheetProtection": _read_sheet_protection,
    "pageMargins": _read_page_margins,
}


def _read_core_sheet(
    sheet: Worksheet,
    style_table: XlsxStyleTable,
    *,
    data_only: bool,
    date_1904: bool,
    package: Any,
    sheet_path: str,
    shared_strings: list[str],
    rich_text: bool = False,
) -> Any:
    shared_formulas: dict[str, tuple[str, str]] = {}
    hyperlinks: list[dict] = []
    table_parts: list[str] = []
    next_row = 1
    max_row = 0
    max_column = 0
    fast = None
    if _FAST_SHEET_DATA:
        from ._fast_sheet import read_sheet_data

        fast = read_sheet_data(
            sheet,
            package,
            sheet_path,
            style_table,
            data_only=data_only,
            date_1904=date_1904,
            shared_strings=shared_strings,
            rich_text=rich_text,
        )
    if fast is None:
        source = package.open_entry(sheet_path)
    else:
        max_row, max_column, remainder = fast
        source = contextlib.nullcontext(io.BytesIO(remainder))
    with source as stream:
        stack = []
        for event, node in safe_iterparse(stream, events=("start", "end")):
            if event == "start":
                stack.append(node)
                continue
            tag = _local(node.tag)
            if tag == "row" and len(stack) >= 2 and _local(stack[-2].tag) == "sheetData":
                row_number, row_max, column_max = _load_row(
                    sheet,
                    node,
                    next_row,
                    style_table,
                    data_only=data_only,
                    date_1904=date_1904,
                    shared=shared_formulas,
                    shared_strings=shared_strings,
                    rich_text=rich_text,
                )
                next_row = row_number + 1
                max_row = max(max_row, row_max)
                max_column = max(max_column, column_max)
                stack[-2].remove(node)
                node.clear()
                stack.pop()
                continue
            if tag == "mergeCell" and (merge_ref := node.get("ref")):
                try:
                    sheet._merged_cells.add(_normalize_range(merge_ref))
                except ValueError:
                    pass
            elif (
                tag in ("oddHeader", "oddFooter", "evenHeader", "evenFooter", "firstHeader", "firstFooter")
                and len(stack) >= 2
                and _local(stack[-2].tag) == "headerFooter"
            ):
                getattr(sheet.HeaderFooter, tag).load_code(node.text)
            elif tag == "hyperlink":
                hyperlinks.append(dict(node.attrib))
            elif tag == "tablePart":
                rid = node.get(f"{{{REL}}}id")
                if rid:
                    table_parts.append(rid)
            elif tag == "conditionalFormatting":
                _read_conditional_formatting(sheet, node, style_table)
            else:
                reader = _ELEMENT_READERS.get(tag)
                if reader is not None:
                    reader(sheet, node)
            if stack:
                stack.pop()

    _settle_bounds(sheet, max_row, max_column)

    # Hyperlinks, table parts and drawings need the worksheet relationships.
    rels = _read_sheet_relationships(package, sheet_path)
    _read_table_parts(sheet, package, sheet_path, rels, table_parts)

    for rel_target, _mode, kind in rels.values():
        if kind.endswith("/drawing"):
            drawing_part = resolve_zip_target(rel_target, posixpath.dirname(sheet_path))
            read_drawing(package, sheet, drawing_part)
    _attach_hyperlinks(sheet, hyperlinks, rels)
    _attach_comments(sheet, package, sheet_path)
    _attach_threaded_comments(sheet, package, sheet_path)
    try:
        read_pivots(package, sheet, sheet_path, rels)
        read_pivot_slicers(package, sheet, sheet_path, rels)
    except (KeyError, ValueError, ET.ParseError):
        pass


def _read_only_bounds(archive: zipfile.ZipFile, sheet_path: str) -> tuple[int, int, int, int] | None:
    """Return ``(min_col, min_row, max_col, max_row)`` from a worksheet
    ``dimension`` ref, or None when the sheet is unsized (as openpyxl)."""
    if not sheet_path.endswith(".xml"):
        return None
    try:
        with archive.open(sheet_path) as stream:
            for _event, node in safe_iterparse(stream, events=("start",)):
                if _local(node.tag) == "dimension" and (dimension_ref := node.get("ref")):
                    try:
                        c1, r1, c2, r2 = parse_cell_range(dimension_ref)
                    except (TypeError, ValueError):
                        return None
                    return c1 + 1, r1 + 1, c2 + 1, r2 + 1
                if _local(node.tag) == "sheetData":
                    return None
    except (KeyError, ET.ParseError, zipfile.BadZipFile):
        return None
    return None


class ReadOnlyCell:
    """A cell value streamed from a read-only worksheet (as openpyxl's)."""

    __slots__ = ("row", "column", "value", "number_format")

    def __init__(self, row: int, column: int, value: Any, number_format: str = "General") -> None:
        self.row = row
        self.column = column
        self.value = value
        self.number_format = number_format

    @property
    def coordinate(self) -> str:
        """The cell reference, such as ``"C5"``."""
        return _coordinate(self.row, self.column)

    @property
    def column_letter(self) -> str:
        """The column letter, such as ``"C"``."""
        return column_label(self.column - 1)

    @property
    def data_type(self) -> str:
        """openpyxl's type code for the value; ``f`` for formula text."""
        if isinstance(self.value, str) and self.value.startswith("="):
            return "f"
        return Cell._type_for(self.value)

    @property
    def is_date(self) -> bool:
        """True when the value is a date, datetime, time or timedelta."""
        return isinstance(self.value, (_datetime.date, _datetime.time, _datetime.timedelta))

    def __eq__(self, other: object) -> bool:
        return isinstance(other, ReadOnlyCell) and (self.row, self.column, self.value) == (
            other.row,
            other.column,
            other.value,
        )

    def __repr__(self) -> str:
        return f"<ReadOnlyCell {self.coordinate}>"


class EmptyCell:
    """Filler for cells absent from a read-only worksheet (openpyxl EMPTY_CELL)."""

    __slots__ = ()
    value = None
    data_type = "n"
    is_date = False

    def __repr__(self) -> str:
        return "<EmptyCell>"


EMPTY_CELL = EmptyCell()


class ReadOnlyWorksheet(Worksheet):
    """Streams rows on demand with openpyxl's read-only semantics.

    Rows and columns use worksheet coordinates: rows missing from the file are
    yielded as empty rows and columns start at ``min_col`` (default 1). Bounds
    come from the stored dimension; without one, ``max_row`` and
    ``max_column`` are None and rows are as wide as their last cell.
    """

    def __init__(
        self, workbook: Workbook, title: str, *, reader: ExcelReader, data_only: bool, index: int | None = None
    ) -> None:
        super().__init__(workbook, title, index=index)
        self._reader = reader
        self._data_only = data_only
        self._loaded = True
        self._min_row = self._min_column = 1
        # Unknown until the bounds are read; the class docstring says so.
        self._max_row = self._max_column = None  # type: ignore[assignment]

    def _set_bounds(self, bounds: Any) -> None:
        if bounds is not None:
            self._min_column, self._min_row, self._max_column, self._max_row = bounds

    @property
    def min_row(self) -> int:
        """The first row of the sheet's dimension."""
        return self._min_row

    @property
    def min_column(self) -> int:
        """The first column of the sheet's dimension."""
        return self._min_column

    @property
    def max_row(self) -> int | None:  # type: ignore[override]  # None until sized, as openpyxl
        """The last row of the dimension stored in the file, or None when it stores none.

        See ``calculate_dimension``.
        """
        return self._max_row

    @property
    def max_column(self) -> int | None:  # type: ignore[override]  # None until sized, as openpyxl
        """The last column of the dimension stored in the file, or None when it stores none.

        See ``calculate_dimension``.
        """
        return self._max_column

    @property
    def dimensions(self) -> str:
        """The used range; raises ValueError when the file stores no dimension."""
        return self.calculate_dimension()

    def calculate_dimension(self, force: bool = False) -> str:
        """Return the used range.

        A sheet whose file stores no dimension raises ValueError, unless ``force=True``
        scans its rows to find the range.
        """
        if not (self._max_row and self._max_column):
            if not force:
                raise ValueError("Worksheet is unsized, use calculate_dimension(force=True)")
            self._calculate_dimension()
        return f"{_coordinate(self._min_row, self._min_column)}:{_coordinate(self._max_row, self._max_column)}"

    def _calculate_dimension(self) -> None:
        max_row = max_column = 0
        for row_number, cells in self._indexed_rows():
            if cells:
                max_row = row_number
                max_column = max(max_column, cells[-1][0] + 1)
        self._max_row, self._max_column = max_row or 1, max_column or 1

    def reset_dimensions(self) -> None:
        """Ignore a wrong stored dimension, as openpyxl's reset_dimensions()."""
        self._max_row = self._max_column = None  # type: ignore[assignment]  # unknown until the bounds are read

    def _indexed_rows(self) -> Any:
        if self._reader._is_xlsb:
            from .._xlsb_read import iter_xlsb_indexed_rows as iter_xlsb_rows

            return iter_xlsb_rows(self._reader, self.title, data_only=self._data_only)
        from .._xlsx_read import iter_xlsx_indexed_rows as iter_xlsx_rows

        return iter_xlsx_rows(self._reader, self.title, self._data_only)

    def _cells_by_row(
        self, min_col: int, min_row: int, max_col: int | None, max_row: int | None, values_only: bool
    ) -> Iterator[tuple[Any, ...]]:
        filler = None if values_only else EMPTY_CELL
        empty_row = (filler,) * (max_col + 1 - min_col) if max_col is not None else ()
        counter = min_row
        last = 1
        for row_number, cells in self._indexed_rows():
            last = row_number
            if max_row is not None and row_number > max_row:
                break
            # Rows missing from the file are yielded as empty rows.
            for _ in range(counter, row_number):
                counter += 1
                yield empty_row
            if counter <= row_number:
                counter += 1
                yield self._row(row_number, cells, min_col, max_col, values_only)
        # As openpyxl: pad up to max_row only when the file has rows past it.
        if max_row is not None and max_row < last:
            for _ in range(counter, max_row + 1):
                yield empty_row

    def _row(
        self,
        row_number: int,
        cells: Any,
        min_col: int,
        max_col: int | None,
        values_only: bool,
    ) -> Any:
        if not cells and not max_col:
            return ()
        last = max_col or cells[-1][0] + 1
        if last < min_col:
            return ()
        row: list[Any] = [None if values_only else EMPTY_CELL] * (last + 1 - min_col)
        for column, value in cells:
            column += 1
            if min_col <= column <= last:
                row[column - min_col] = value if values_only else ReadOnlyCell(row_number, column, value)
        return tuple(row)

    @overload
    def iter_rows(
        self,
        min_row: int | None = None,
        max_row: int | None = None,
        min_col: int | str | None = None,
        max_col: int | str | None = None,
        values_only: Literal[False] = False,
    ) -> Iterator[tuple[Any, ...]]: ...
    @overload
    def iter_rows(
        self,
        min_row: int | None = None,
        max_row: int | None = None,
        min_col: int | str | None = None,
        max_col: int | str | None = None,
        *,
        values_only: Literal[True],
    ) -> Iterator[tuple[Any, ...]]: ...
    @overload
    def iter_rows(
        self,
        min_row: int | None = None,
        max_row: int | None = None,
        min_col: int | str | None = None,
        max_col: int | str | None = None,
        values_only: bool = False,
    ) -> Iterator[tuple[Any, ...]]: ...
    def iter_rows(
        self,
        min_row: int | None = None,
        max_row: int | None = None,
        min_col: int | str | None = None,
        max_col: int | str | None = None,
        values_only: bool = False,
    ) -> Iterator[tuple[Any, ...]]:
        """Stream the rows of a range as tuples of read-only cells, or of values with
        ``values_only``.

        Rows missing from the file come back empty.
        """
        min_col = _coerce_column(min_col) if min_col else 1
        min_row = int(min_row) if min_row else 1
        max_col = (_coerce_column(max_col) if max_col else None) or self._max_column
        max_row = int(max_row) if max_row else self._max_row
        return self._cells_by_row(min_col, min_row, max_col, max_row, values_only)

    def iter_cols(self, *args: Any, **kwargs: Any) -> NoReturn:
        """Not available in read-only mode: raises AttributeError."""
        raise AttributeError("iter_cols is not available in read-only mode")

    def cell(  # type: ignore[override]  # read-only cells
        self,
        row: int,
        column: int | str,
        value: Any = None,
    ) -> ReadOnlyCell | EmptyCell:
        """Return the read-only cell at ``row`` and ``column``, or an empty cell.

        Each call scans the sheet; use ``iter_rows`` to read many cells.
        """
        if value is not None:
            raise AttributeError("read-only worksheets cannot be modified")
        column = _coerce_column(column)
        for cells in self._cells_by_row(column, int(row), column, int(row), False):
            if cells:
                first: ReadOnlyCell | EmptyCell = cells[0]
                return first
        return EMPTY_CELL

    def __getitem__(self, key: str | int | slice) -> Any:
        """Address rows, columns and ranges as openpyxl's read-only sheet does.

        ``ro["A1"]`` is one cell, ``ro["1:3"]``/``ro[1:3]`` rows of cells, and
        ``ro["2"]`` its cells. Column ranges need ``iter_cols``, which a
        streaming sheet cannot provide, so they raise AttributeError as in
        openpyxl.
        """
        if isinstance(key, slice):
            if not key.start or not key.stop:
                raise IndexError(f"{key} is not a valid coordinate or range")
            key = f"{key.start}:{key.stop}"
        elif isinstance(key, int) and not isinstance(key, bool):
            key = str(key)
        elif not isinstance(key, str):
            raise TypeError("worksheet indices must be A1 references or row numbers")

        min_col, min_row, max_col, max_row = range_boundaries(key)
        if not any((min_col, min_row, max_col, max_row)):
            raise IndexError(f"{key!r} is not a valid coordinate or range")
        if min_row is None:
            return tuple(self.iter_cols(min_col, max_col))
        if min_col is None:
            rows = tuple(
                self.iter_rows(
                    min_row=min_row,
                    max_row=max_row,
                    max_col=self.max_column,
                )
            )
            return rows[0] if min_row == max_row else rows
        if ":" not in key:
            return self.cell(min_row, min_col)
        return tuple(
            self.iter_rows(
                min_row=min_row,
                min_col=min_col,
                max_row=max_row,
                max_col=max_col,
            )
        )

    def __setitem__(self, key: str, value: Any) -> NoReturn:
        raise AttributeError("read-only worksheets cannot be modified")

    def append(self, iterable: Iterable[Any]) -> NoReturn:
        """Not available: read-only worksheets cannot be modified."""
        raise AttributeError("read-only worksheets cannot be modified")


def load_workbook(
    filename: str | os.PathLike[str] | IO[bytes],
    *,
    read_only: bool = False,
    data_only: bool = False,
    keep_vba: bool = False,
    rich_text: bool = False,
    keep_links: bool = True,
) -> Workbook:
    """Load an XLSX/XLSM workbook, or stream an XLSB/XLSX with ``read_only``.

    The fast ``ExcelReader`` remains the best choice for raw value extraction.
    This function adds coordinates, styles, merges, dimensions and editing.

    Args:
        filename: Path to an ``.xlsx``, ``.xlsm`` or ``.xlsb`` file, a
            ``scheme://`` URI opened through fsspec, or a binary file object
            such as ``io.BytesIO``. The object is not closed.
        read_only: Stream rows instead of building the full model. Read-only
            sheets cannot be edited or saved.
        data_only: Return cached formula results instead of formula text.
        keep_vba: Keep the VBA project of an ``.xlsm`` workbook.
        rich_text: Preserve rich-text runs as `CellRichText` values.
        keep_links: Keep external workbook links in the model.

    Examples:
        Read a value, edit it and save a copy:

        ```python
        from xlspy import load_workbook

        workbook = load_workbook("report.xlsx")
        sheet = workbook["Sales"]
        print(sheet["A1"].value)
        sheet["B2"] = 130
        workbook.save("report-updated.xlsx")
        workbook.close()
        ```

        Stream a large sheet without loading it whole:

        ```python
        workbook = load_workbook("large.xlsb", read_only=True)
        for row in workbook["Data"].iter_rows(min_row=1, max_row=5, values_only=True):
            print(row)
        workbook.close()
        ```

    See Also:
        `ExcelReader` for the fastest values-only path, and `Workbook` for the
        in-memory model this function returns.
    """
    path = _source_reference(filename)
    staged_directory: str | None = None
    if path is None:
        raise TypeError("filename must be a path or a binary file object, not None")
    if is_remote_uri(path):
        # The updater and the reader each open the package by path: keep one
        # local copy for the life of the workbook, as for a file object.
        source_label = path
        staged_directory = tempfile.mkdtemp(prefix="xlspy-source-")
        staged = os.path.join(staged_directory, "workbook.xlsx")
        try:
            download_remote(path, staged)
        except BaseException:
            shutil.rmtree(staged_directory, ignore_errors=True)
            raise
        path = staged
    elif isinstance(path, str):
        source_label = path
    else:
        # A file object: copy it once into a private temporary file, because
        # the updater and the reader each open the package by path. The copy
        # lives as long as the workbook; close() removes it. openpyxl reads a
        # stream from its start, so rewind the caller's object first: a stream
        # left at EOF by save() is the normal way to hand a workbook over.
        source = path
        try:
            source.seek(0)
        except (AttributeError, OSError):
            pass
        staged_directory = tempfile.mkdtemp(prefix="xlspy-source-")
        staged = os.path.join(staged_directory, "workbook.xlsx")
        try:
            with open(staged, "wb") as target:
                shutil.copyfileobj(source, target)
        except BaseException:
            shutil.rmtree(staged_directory, ignore_errors=True)
            raise
        source_label, path = _source_label(filename), staged
    with reading(source_label):
        try:
            workbook = _load_workbook(
                path,
                read_only=read_only,
                data_only=data_only,
                keep_vba=keep_vba,
                rich_text=rich_text,
                keep_links=keep_links,
            )
        except BaseException:
            if staged_directory is not None:
                shutil.rmtree(staged_directory, ignore_errors=True)
            raise
    if staged_directory is not None:
        workbook._source_staging = weakref.finalize(workbook, shutil.rmtree, staged_directory, ignore_errors=True)
    return workbook


def _read_only_workbook(reader: ExcelReader, path: str, *, data_only: bool) -> Workbook:
    """A read-only Workbook whose sheets stream rows from ``reader`` (already open)."""
    workbook = Workbook()
    workbook._sheets.clear()
    workbook._read_only = True
    workbook._loaded = True
    workbook._data_only = data_only
    workbook._source_path = path
    cellless = set(reader.get_chartsheet_names())
    archive = reader._zip()
    for index, name in enumerate(reader.get_sheet_names()):
        if name in cellless:
            continue  # as in a full load, chartsheets are not worksheets
        sheet = ReadOnlyWorksheet(workbook, name, reader=reader, data_only=data_only, index=index)
        if reader._is_xlsb:
            from .._xlsb_read import sheet_dimension

            sheet._set_bounds(sheet_dimension(reader, name))
        else:
            part = reader._sheet_part(name)
            if part is not None:
                sheet._set_bounds(_read_only_bounds(archive, part))
        workbook._sheets.append(sheet)
    if workbook._sheets:
        workbook._active_index = 0
    return workbook


def _load_workbook(
    path: str, *, read_only: bool, data_only: bool, keep_vba: bool, rich_text: bool, keep_links: bool
) -> Workbook:
    if read_only:
        reader = ExcelReader(path)
        reader.open(path)
        try:
            return _read_only_workbook(reader, path, data_only=data_only)
        except BaseException:
            reader.close()  # the workbook is not returned, so nothing else closes it
            raise

    if _is_xlsb_source(path):
        from ._xlsb_reader import load_workbook_xlsb

        return load_workbook_xlsb(path, data_only=data_only)

    updater = XlsxUpdater(path)
    try:
        workbook = _load_xlsx_workbook(updater, path, data_only=data_only, rich_text=rich_text)
        if keep_vba:
            # As openpyxl: the source package, from which a new workbook
            # saved as .xlsm takes its VBA project. A loaded workbook keeps
            # its own whether or not this is set.

            with open(path, "rb") as source:
                workbook.vba_archive = SafeZipFile(io.BytesIO(source.read()))
        return workbook
    except BaseException:
        # A failed load (or an interrupt) must not leave the updater's temporary package behind.
        updater.close()
        raise


def _read_defined_print_names(workbook_root: ET.Element, sheet_nodes: list[ET.Element]) -> dict[str, dict[str, str]]:
    """Print areas and titles by sheet name (``localSheetId`` counts every sheet)."""
    print_names: dict[str, dict[str, str]] = {}
    for node in workbook_root.findall(f"{{{MAIN}}}definedNames/{{{MAIN}}}definedName"):
        name = node.get("name")
        if name not in ("_xlnm.Print_Area", "_xlnm.Print_Titles"):
            continue
        local_id = node.get("localSheetId")
        if local_id is None:
            continue
        try:
            owner = sheet_nodes[int(local_id)].get("name")
        except (TypeError, ValueError, IndexError):
            continue
        if owner is not None:
            print_names.setdefault(owner, {})[name] = node.text or ""
    return print_names


def _load_xlsx_workbook(updater: Any, path: str, *, data_only: bool, rich_text: bool) -> Workbook:
    handle = PackageHandle(updater)
    package = handle.package
    workbook = Workbook()
    workbook._sheets.clear()
    workbook._loaded = True
    workbook._data_only = data_only
    workbook._updater = updater
    workbook._source_path = path
    workbook._loaded_worksheet_names = set()
    workbook._properties = _read_properties(package)

    workbook_xml = package.get("xl/workbook.xml").decode("utf-8")
    workbook_root = safe_fromstring(workbook_xml)
    _read_workbook_metadata(workbook, workbook_root, package)
    workbook._loaded_workbook_meta = _workbook_meta_signature(workbook)
    rels_root = safe_fromstring(package.get("xl/_rels/workbook.xml.rels"))
    relationships = {}
    for node in rels_root:
        rid = node.get("Id")
        target = node.get("Target")
        if rid and target:
            relationships[rid] = (
                node.get("Type", ""),
                resolve_zip_target(target, "xl"),
            )
    active_tab = 0
    view = workbook_root.find(f"{{{MAIN}}}bookViews/{{{MAIN}}}workbookView")
    if view is not None:
        try:
            active_tab = int(view.get("activeTab", "0"))
        except ValueError:
            active_tab = 0

    worksheet_entries = []
    chartsheet_entries = []
    sheet_nodes = workbook_root.findall(f"{{{MAIN}}}sheets/{{{MAIN}}}sheet")
    print_names = _read_defined_print_names(workbook_root, sheet_nodes)
    for sheet_node in sheet_nodes:
        name = sheet_node.get("name")
        rid = sheet_node.get(f"{{{REL}}}id")
        if not name or not rid or rid not in relationships:
            continue
        rel_type, target = relationships[rid]
        if rel_type.endswith("/worksheet"):
            worksheet_entries.append((name, target, sheet_node.get("state", "visible")))
        elif rel_type.endswith("/chartsheet"):
            chartsheet_entries.append((name, target, sheet_node.get("state", "visible")))

    style_table = XlsxStyleTable.from_xml(package.get("xl/styles.xml") if package.has("xl/styles.xml") else None)
    workbook._styles = style_table
    named_styles: list[Any] = list(style_table.named_style_defs.values())
    if not named_styles:
        named_styles = list(style_table.named_styles) or ["Normal"]
    workbook.named_styles = NamedStyleList(named_styles)
    workbook._loaded_worksheet_names = {name for name, _path, _state in worksheet_entries}

    shared_strings: list = []
    if package.has("xl/sharedStrings.xml"):
        if rich_text:
            shared_strings = parse_rich_shared_strings(package.get("xl/sharedStrings.xml"))
        else:
            shared_strings = [
                xstring_unescape(value) for value in parse_shared_strings_xml(package.get("xl/sharedStrings.xml"))
            ]

    for index, (name, sheet_path, state) in enumerate(worksheet_entries):
        sheet = Worksheet(workbook, name, index=index)
        sheet._loaded = True
        sheet._path = sheet_path
        sheet._sheet_state = state
        _read_core_sheet(
            sheet,
            style_table,
            data_only=data_only,
            date_1904=handle.date_1904,
            package=package,
            sheet_path=sheet_path,
            shared_strings=shared_strings,
            rich_text=rich_text,
        )
        _read_print_names(sheet, print_names.get(name, {}))
        sheet._meta_signature = _meta_signature(sheet)
        sheet._saved_print_settings = print_settings_for(sheet)
        mark_objects_saved(sheet)
        workbook._sheets.append(sheet)

    if not workbook._sheets and not chartsheet_entries:
        raise ValueError("No worksheets were found in workbook.xml")

    for index, (name, part, state) in enumerate(chartsheet_entries):
        chartsheet = Chartsheet(workbook, name, index=index)
        chartsheet.sheet_state = state
        chartsheet._part = part
        read_chartsheet(package, part, name, chartsheet)
        workbook._chartsheets.append(chartsheet)
    if not workbook._sheets:
        workbook._sheets = []
        workbook._active_index = 0
    else:
        workbook._active_index = min(max(active_tab, 0), len(workbook._sheets) - 1)
    workbook._loaded_active_index = workbook._active_index
    _remember_properties(workbook)
    try:
        # localSheetId counts every <sheet>, including chartsheets.
        all_sheets = [node.get("name", "") for node in workbook_root.findall(f"{{{MAIN}}}sheets/{{{MAIN}}}sheet")]
        workbook._defined_names = DefinedNameList(workbook, read_defined_names(workbook_xml, all_sheets))
    except (TypeError, ValueError, IndexError, ET.ParseError):
        workbook._defined_names = DefinedNameList(workbook)
    workbook._loaded_defined_names = {
        (item.name, item.formula, item.scope, item.hidden, item.comment) for item in workbook._defined_names
    }
    workbook._defined_names_dirty = False
    return workbook
