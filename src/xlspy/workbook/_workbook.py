"""The Workbook model."""

from __future__ import annotations
from ..exceptions import UnsupportedFeatureError
import copy
import io
import zipfile
from dataclasses import replace
import datetime as _datetime
from typing import TYPE_CHECKING, Any
from ..formulas import ArrayFormula, DataTableFormula, Formula
from .._metadata import DefinedName
from .._vba import check_vba_name, read_vba_project
from ..refs import check_sheet_name, quote_sheet_name
from ..styles import (
    NamedStyle,
    NamedStyleList,
)
from ._styles import XlsxStyleTable
from ._coords import MultiCellRange
from ._properties import (
    BookView,
    CalcProperties,
    CustomPropertyList,
    DefinedNameList,
    DocumentProperties,
    SheetViewList,
    WorkbookSecurity,
)
from ._editability import EditabilityIssue, editability_issues
from ._worksheet import Chartsheet, Worksheet, WriteOnlyWorksheet

if TYPE_CHECKING:
    from .._output import WriteTarget


class Workbook:
    """An Excel workbook in memory, with openpyxl's interface.

    ``Workbook()`` starts with one empty sheet; ``load_workbook`` opens a file.
    ``save`` writes a new workbook as XLSB or XLSX/XLSM by the file extension,
    and a loaded workbook in the format it was loaded from.

    Examples:
        Build a workbook cell by cell, like openpyxl:

        ```python
        from xlspy import Workbook

        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "Data"
        sheet["A1"] = "Item"
        sheet["A2"] = 1200
        workbook.save("book.xlsx")
        workbook.close()
        ```

        ``save`` chooses the format from the extension, so ``"book.xlsb"``
        writes a binary XLSB package from the same code.

    See Also:
        `load_workbook` to open an existing file, and `XlsxWriter` /
        `XlsbWriter` for the faster row-oriented API.
    """

    # Set by the loaders and the XLSB saver; a workbook built in memory has none of them.
    _updater: Any
    _xlsb_styles_path: Any
    _loaded_defined_names: Any

    def __init__(self, write_only: bool = False, iso_dates: bool = False) -> None:
        self.write_only = bool(write_only)
        self.iso_dates = bool(iso_dates)
        self._sheets: list[Worksheet] = []
        self._chartsheets: list[Chartsheet] = []
        self._active_index = 0
        self._styles = XlsxStyleTable.empty()
        self._styles_dirty = False
        self._properties = DocumentProperties()
        self._saved_properties: tuple[str, str] | None = None
        self._defined_names = DefinedNameList(self)
        self._defined_names_dirty = False
        self.template = False
        self.is_template = False
        self.code_name: str | None = None
        self.encoding = "utf-8"
        self.epoch = _datetime.datetime(1899, 12, 30)
        self.vba_archive: zipfile.ZipFile | None = None
        self._vba_added = False
        self.security = WorkbookSecurity()
        self.calculation = CalcProperties()
        self.views = [BookView()]
        self.custom_doc_props = CustomPropertyList()
        self.external_links: list = []
        # openpyxl's read-only package views: xlspy keeps neither package
        # relationships nor the theme bytes in the model.
        self.rels: list = []
        self.shared_strings: list[str] = []
        self.loaded_theme: bytes | None = None
        self.named_styles = NamedStyleList(["Normal"])
        self._format = "xlsx"
        self._loaded = False
        self._data_only = False
        self._loaded_active_index = 0
        self._loaded_workbook_meta: tuple[Any, ...] | None = None
        self._read_only = False
        self._updater = None
        self._source_path: str | None = None
        # Removes the private copy load_workbook staged from a file object.
        self._source_staging: Any = None
        self._sheet_visibility: dict[str, str] = {}
        self._loaded_worksheet_names: set[str] = set()
        self._mark_loaded = False
        if not self.write_only:
            self.create_sheet("Sheet")

    def __repr__(self) -> str:
        return f"<Workbook {self.sheetnames!r}>"

    def add_vba_project(self, project: Any) -> None:
        """Embed a VBA project (``vbaProject.bin``) in a new macro-enabled workbook.

        ``project`` may be a path, bytes or a binary file object. Save the
        workbook as ``.xlsm`` or ``.xltm``; another extension is refused rather
        than dropping the project silently.
        """
        data = read_vba_project(project)
        buffer = io.BytesIO()
        with zipfile.ZipFile(buffer, "w") as archive:
            archive.writestr("xl/vbaProject.bin", data)
        buffer.seek(0)
        if self.vba_archive is not None:
            self.vba_archive.close()
        self.vba_archive = zipfile.ZipFile(buffer, "r")
        self._vba_added = True

    def set_vba_name(self, name: str) -> None:
        """Set the VBA project's code name (``workbookPr/@codeName``)."""
        self.code_name = check_vba_name(name)

    @property
    def sheetnames(self) -> list[str]:
        """The worksheet names, in order.

        Chartsheets are kept in ``chartsheets`` and are not listed here. This
        is deliberate: openpyxl's ``sheetnames`` includes chartsheets, so code
        that needs them must read ``chartsheets``.
        """
        return [sheet.title for sheet in self._sheets]

    def __contains__(self, key: object) -> bool:
        """True when a worksheet with this title exists, as ``"Name" in wb``.

        Chartsheets are not tested; openpyxl's ``__contains__`` tests them too.
        """
        return isinstance(key, str) and key in self.sheetnames

    def _default_sheet_title(self) -> str:
        """The next default title, picked the way openpyxl picks it.

        ``"Sheet"`` when it is free; otherwise ``"Sheet<N>"`` with ``N`` one
        more than the highest numbered default name already present. So the
        second sheet of a new workbook is ``"Sheet1"``.
        """
        base = "Sheet"
        taken = {sheet.title.casefold() for sheet in self._all_sheets()}
        if base.casefold() not in taken:
            return base
        numbers = [
            int(name[len(base) :]) for name in taken if name.startswith(base.casefold()) and name[len(base) :].isdigit()
        ]
        return f"{base}{max(numbers, default=0) + 1}"

    def _check_title(self, title: str, sheet: Worksheet | Chartsheet | None = None) -> None:
        """Raise unless ``title`` can name ``sheet`` (default: a new sheet).

        Excel's naming rules apply, and no other worksheet or chartsheet may
        have the name in any letter case.
        """
        check_sheet_name(title)
        folded = title.casefold()
        for other in self._all_sheets():
            if other is not sheet and other.title.casefold() == folded:
                raise ValueError(f"a sheet named {other.title!r} already exists")

    @property
    def read_only(self) -> bool:
        """True for a workbook loaded with ``read_only=True``, which cannot be saved."""
        return self._read_only

    @read_only.setter
    def read_only(self, value: bool) -> None:
        self._read_only = bool(value)

    @property
    def data_only(self) -> bool:
        """True when the workbook was loaded with ``data_only=True``."""
        return self._data_only

    @property
    def excel_base_date(self) -> _datetime.datetime:
        """The base date of serial date numbers, as openpyxl names ``epoch``."""
        return self.epoch

    @property
    def path(self) -> str:
        """The workbook part name."""
        return "/xl/workbook.xml"

    @property
    def mime_type(self) -> str:
        """The content type the workbook's extension stands for."""
        if self.vba_archive is not None:
            return (
                "application/vnd.ms-excel.template.macroEnabled.main+xml"
                if self.template
                else "application/vnd.ms-excel.sheet.macroEnabled.main+xml"
            )
        if self.template:
            return "application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml"
        return "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"

    @property
    def style_names(self) -> list[str]:
        """The names of the workbook's named styles, as openpyxl lists them."""
        return [entry if isinstance(entry, str) else entry.name for entry in self.named_styles]

    @property
    def worksheets(self) -> list[Worksheet]:
        """The worksheets, in order (a new list)."""
        return list(self._sheets)

    @property
    def chartsheets(self) -> list[Chartsheet]:
        """The chartsheets, in order (a new list)."""
        return list(self._chartsheets)

    @property
    def active(self) -> Worksheet:
        """The active worksheet; set it with a worksheet or its index."""
        if not self._sheets:
            self.create_sheet()
        return self._sheets[self._active_index]

    @active.setter
    def active(self, value: int | Worksheet) -> None:
        if isinstance(value, int) and not isinstance(value, bool):
            self._active_index = value
        elif value in self._sheets:
            self._active_index = self._sheets.index(value)
        else:
            raise ValueError("active must be a sheet index or Worksheet")

    def __getitem__(self, key: int | str) -> Worksheet:
        if isinstance(key, int) and not isinstance(key, bool):
            return self._sheets[key]
        for sheet in self._sheets:
            if sheet.title == key:
                return sheet
        raise KeyError(f"Worksheet {key!r} does not exist")

    def get_sheet_by_name(self, name: str) -> Worksheet:
        """Return the worksheet called ``name``; the same as ``wb[name]``."""
        return self[name]

    def get_sheet_names(self) -> list[str]:
        """The worksheet names, as openpyxl's deprecated alias for ``sheetnames``."""
        return self.sheetnames

    def get_index(self, worksheet: Worksheet | str) -> int:
        """Return the 0-based position of ``worksheet`` or its title, as openpyxl's alias for ``index``."""
        return self.index(worksheet)

    def index(self, worksheet: Worksheet | str) -> int:
        """Return the 0-based position of ``worksheet``, or of a sheet title."""
        if isinstance(worksheet, str):
            for position, sheet in enumerate(self._sheets):
                if sheet.title == worksheet:
                    return position
            raise ValueError(f"Worksheet {worksheet!r} does not exist")
        return self._sheets.index(worksheet)

    def create_sheet(self, title: str | None = None, index: int | None = None) -> Worksheet:
        """Add a worksheet and return it.

        Without a title it is named like openpyxl names it: ``"Sheet"``, then
        ``"Sheet1"``, ``"Sheet2"`` and so on, skipping a name already taken.
        Without an index it is added last.
        """
        if title is None:
            title = self._default_sheet_title()
        self._check_title(title)
        cls = WriteOnlyWorksheet if self.write_only else Worksheet
        sheet = cls(self, title, index=index)
        if index is None:
            self._sheets.append(sheet)
        else:
            self._sheets.insert(index, sheet)
            for position, item in enumerate(self._sheets):
                item._index = position
        sheet._loaded = self._loaded
        return sheet

    def _all_sheets(self) -> tuple[Worksheet | Chartsheet, ...]:
        """Worksheets, then chartsheets: every sheet name in the workbook."""
        return (*self._sheets, *self._chartsheets)

    def create_chartsheet(self, title: str | None = None, index: int | None = None) -> Chartsheet:
        """Add a chartsheet after the other sheets (XLSX only), as openpyxl does."""
        if self.write_only:
            raise TypeError("create_chartsheet is not available in write-only mode")
        if title is None:
            taken = {sheet.title.casefold() for sheet in self._all_sheets()}
            number = 1
            while f"chart{number}" in taken:
                number += 1
            title = f"Chart{number}"
        self._check_title(title)
        count = len(self._sheets) + len(self._chartsheets)
        if index is not None and index < count:
            raise UnsupportedFeatureError("new chartsheets are added after the other sheets")
        sheet = Chartsheet(self, title, index=count)
        self._chartsheets.append(sheet)
        return sheet

    def move_sheet(self, sheet: Worksheet | str, offset: int = 0) -> None:
        """Move a sheet ``offset`` positions (negative: towards the front), as openpyxl does."""
        if isinstance(sheet, str):
            sheet = self[sheet]
        if sheet not in self._sheets:
            raise ValueError("worksheet is not part of this workbook")
        active = self._sheets[self._active_index] if self._sheets else None
        index = self._sheets.index(sheet)
        self._sheets.remove(sheet)
        self._sheets.insert(max(0, min(index + offset, len(self._sheets))), sheet)
        for position, item in enumerate(self._sheets):
            item._index = position
        if active is not None:
            self._active_index = self._sheets.index(active)

    def remove(self, worksheet: Worksheet) -> None:
        """Remove ``worksheet`` from the workbook."""
        if worksheet not in self._sheets:
            raise ValueError("worksheet is not part of this workbook")
        self._sheets.remove(worksheet)
        if self._active_index >= len(self._sheets):
            self._active_index = max(0, len(self._sheets) - 1)
        if self._loaded:
            self._mark_loaded = True

    def remove_sheet(self, worksheet: Worksheet) -> None:
        """Remove ``worksheet``, as openpyxl's deprecated alias for ``remove``."""
        self.remove(worksheet)

    def copy_worksheet(self, from_worksheet: Worksheet) -> Worksheet:
        """Copy a worksheet to a new sheet named after it, and return the copy.

        Cells with their styles, notes and links, merged ranges, row and column sizes,
        the view, filter and page settings are copied. Charts, images, tables, data
        validations and conditional formats are not.
        """
        if self.write_only:
            raise TypeError("copy_worksheet is not available in write-only mode")
        title = from_worksheet.title
        base = f"{title} Copy"
        counter = 1
        taken = {sheet.title.casefold() for sheet in self._all_sheets()}
        while title.casefold() in taken:
            title = base if counter == 1 else f"{base}{counter - 1}"
            counter += 1
        target = self.create_sheet(title)
        for row_number, row in from_worksheet._cells.items():
            for column, cell in row.items():
                new_cell = target.cell(row_number, column, cell.value)
                new_cell._style_id = cell._style_id
                # Own copies, as openpyxl makes: editing one sheet leaves the other alone.
                new_cell._comment = copy.copy(cell.comment)
                new_cell._hyperlink = copy.copy(cell.hyperlink)
                new_cell._named_style = cell._named_style
        target._merged_cells = MultiCellRange(from_worksheet._merged_cells.ranges)
        target._threaded_comments = copy.deepcopy(from_worksheet._threaded_comments)
        # A copy is a separate conversation: give its messages new ids when saved.
        for ref, thread in target._threaded_comments.items():
            thread.id = None
            for reply in thread.replies:
                reply.id = None
                reply._parent_id = None
            target._dirty_threaded_comments.add(ref)
        for name in ("_column_dimensions", "_row_dimensions"):
            getattr(target, name).update(copy.deepcopy(dict(getattr(from_worksheet, name))))
        target._row_heights = dict(from_worksheet._row_heights)
        target._hidden_rows = set(from_worksheet._hidden_rows)
        target._freeze_panes = from_worksheet.freeze_panes
        target._auto_filter = copy.deepcopy(from_worksheet.auto_filter)
        target._sheet_state = from_worksheet.sheet_state
        target._sheet_properties = copy.deepcopy(from_worksheet.sheet_properties)
        target._sheet_view = copy.deepcopy(from_worksheet.sheet_view)
        # The view list holds the object, not a copy; rebind it or ``views``
        # keeps reporting the default view the new sheet was created with.
        target._views = SheetViewList(target._sheet_view)
        for name in (
            "page_setup",
            "page_margins",
            "print_options",
            "HeaderFooter",
            "sheet_format",
            "row_breaks",
            "col_breaks",
            "ignored_errors",
        ):
            setattr(target, name, copy.deepcopy(getattr(from_worksheet, name)))
        target._mark_dirty("copy")
        return target

    @property
    def properties(self) -> DocumentProperties:
        """The document properties: title, author, dates and so on."""
        return self._properties

    @properties.setter
    def properties(self, value: DocumentProperties) -> None:
        if not isinstance(value, DocumentProperties):
            raise TypeError("properties must be DocumentProperties")
        self._properties = value

    def add_named_style(self, style: NamedStyle) -> None:
        """Register a NamedStyle so that cells can use it by name."""
        if not isinstance(style, NamedStyle):
            raise TypeError("style must be a NamedStyle")
        self._styles.add_named_style(style)
        self.named_styles.add(style)
        self._styles_dirty = True

    def create_named_range(
        self, name: str, worksheet: Worksheet | None = None, value: str | None = None, scope: str | None = None
    ) -> None:
        """Add a defined name, as openpyxl's deprecated ``create_named_range``.

        Prefer ``workbook.defined_names[name] = DefinedName(...)``.
        """
        if value is None:
            raise ValueError("a named range needs a value")
        if worksheet is not None:
            value = f"{quote_sheet_name(worksheet.title)}!{value}"
        self.defined_names.add(DefinedName(name, value, scope))

    @property
    def defined_names(self) -> DefinedNameList:
        """The workbook's defined names."""
        if not isinstance(self._defined_names, DefinedNameList):
            self._defined_names = DefinedNameList(self, self._defined_names)
        return self._defined_names

    def _rename_sheet(self, sheet: Worksheet, title: str) -> None:
        """Point formulas, validations, conditional formats, internal links and
        defined names at the new title, as Excel does (loaded charts: on save)."""
        from ..formula.sheets import rename_sheet_references

        old = sheet.title

        def renamed(text: Any) -> Any:
            if not isinstance(text, str) or "!" not in text:
                return text
            return rename_sheet_references(text, old, title)

        for other in self._sheets:
            for row in other._cells.values():
                for cell in row.values():
                    link = cell._hyperlink
                    if link is not None and link.is_internal:
                        target = "#" + renamed(link.location)
                        if target != link.target:
                            cell.hyperlink = replace(link, target=target)
                    formula = cell._formula
                    if formula is None:
                        continue
                    if isinstance(formula, DataTableFormula):
                        # A data-table formula has no text to rename.
                        continue
                    text = formula.text if isinstance(formula, (Formula, ArrayFormula)) else formula
                    updated = renamed(text)
                    if updated != text:
                        if isinstance(formula, ArrayFormula):
                            cell.value = ArrayFormula(formula.ref, updated)
                        elif isinstance(formula, Formula):
                            cell.value = replace(formula, text=updated)
                        else:
                            cell.value = "=" + updated
            for index, rule in enumerate(other._data_validations):
                values = {name: renamed(getattr(rule, name)) for name in ("formula1", "formula2")}
                if any(values[name] != getattr(rule, name) for name in values):
                    other._data_validations[index] = replace(rule, **values)
            for item in other.conditional_formatting:
                for index, rule in enumerate(item.rules):
                    formulas = getattr(rule, "formula", None)
                    if formulas:
                        updated = tuple(renamed(text) for text in formulas)
                        if updated != tuple(formulas):
                            item.rules[index] = replace(rule, formula=updated)
        names = self.defined_names
        names._items = [
            DefinedName(
                item.name,
                renamed(item.formula),
                title if item.scope == old else item.scope,
                item.localSheetId,
                item.hidden,
                item.comment,
            )
            if renamed(item.formula) != item.formula or item.scope == old
            else item
            for item in names._items
        ]
        if self._loaded:
            self._mark_loaded = True

    def editability_report(self) -> list[EditabilityIssue]:
        """Return preserved-only or read-only features that limit editing this workbook.

        The report is advisory and raises nothing: an empty list means xlspy
        found no known preserved-only feature in a loaded workbook, not that
        every later edit is guaranteed to succeed. Issues name the sheet and
        object and include a suggested alternative.

        Examples:
            Check a loaded workbook before editing it:

            ```python
            workbook = load_workbook("report.xlsx")
            for issue in workbook.editability_report():
                print(issue.code, issue.describe())
            ```
        """
        return editability_issues(self)

    def save(self, filename: WriteTarget) -> None:
        """Write the workbook to ``filename``, a path, a ``scheme://`` URI or a
        writable binary file.

        A URI is uploaded through fsspec; the extension of its path chooses the
        format. Raises ValueError for a workbook loaded with ``read_only=True``.
        """
        if self._read_only:
            raise ValueError("a read-only workbook cannot be saved")
        from ._writer import save_workbook

        save_workbook(self, filename)

    def close(self) -> None:
        """Release the files held by a loaded or read-only workbook."""
        if self._updater is not None:
            self._updater.close()
            self._updater = None
        for sheet in self._sheets:
            reader = getattr(sheet, "_reader", None)
            if reader is not None:
                reader.close()
                sheet._reader = None
        if self._source_staging is not None:
            self._source_staging()  # removes the staged copy now, not at collection
            self._source_staging = None
