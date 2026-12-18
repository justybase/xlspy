from __future__ import annotations
from importlib.metadata import PackageNotFoundError as _PackageNotFoundError, version as _metadata_version
from typing import Any

from .exceptions import InvalidFileError, UnsupportedFeatureError, XlspyError
from .writer import XlsbWriter
from .xlsx_writer import XlsxWriter
from .xlsb_updater import XlsbUpdater
from .xlsx_updater import XlsmUpdater, XlsxUpdater
from .reader import ExcelReader
from .formats import F
from .styles import (
    Alignment,
    Border,
    CellIsRule,
    Color,
    ColorScaleRule,
    DataBarRule,
    DifferentialStyle,
    ExcelTable,
    Font,
    FormatObject,
    FormulaRule,
    GradientFill,
    IconSetRule,
    TopBottomRule,
    AboveAverageRule,
    TextRule,
    DuplicateRule,
    TimePeriodRule,
    BlanksRule,
    PatternFill,
    Protection,
    Side,
    Stop,
    Style,
    StyleArray,
)
from .rich_text import CellRichText, InlineFont, TextBlock
from .charts import (
    Chart,
    ChartAxis,
    ChartLegend,
    ChartMarker,
    ChartSeries,
    DataLabels,
    ErrorBars,
    Trendline,
    LoadedChart,
)
from .data_validation import DataValidation
from .external_links import ExternalLink
from .formulas import ArrayFormula, DataTableFormula, Formula
from .ignored_errors import IgnoredError
from .comments import Comment
from .threaded_comments import ThreadedComment
from ._metadata import DefinedName, SheetProtection, WorkbookProtection
from .hyperlinks import Hyperlink
from .images import Image
from .shapes import Shape
from .slicers import LoadedPivotSlicer, LoadedTimeline, PivotSlicer, Slicer, Timeline
from .sparklines import SparklineGroup
from .pivots import LoadedPivotField, LoadedPivotTable, PivotTable, PivotValue
from .outline import Group
from .printing import PageMargins, PrintSettings
from ._sheet_options import SheetOptions
from .dataframe import dataframe_to_rows, iter_dataframes, read_dataframe, to_xlsb, to_xlsx

try:  # pyproject.toml is the single source of the version
    __version__ = _metadata_version("xlspy")
except _PackageNotFoundError:  # imported from a source tree that was never installed
    __version__ = "0+unknown"


def register_pandas() -> None:
    """Register xlspy's optional ``"xlspy"`` engine with pandas.

    After calling this (or ``import xlspy.pandas_engine``), ``DataFrame.to_excel``
    and ``pd.ExcelWriter`` accept ``engine="xlspy"`` for ``.xlsx`` and ``.xlsb``
    files.  ``import xlspy`` itself never imports pandas.
    """
    from .pandas_engine import register_pandas_engine

    register_pandas_engine()


_WORKBOOK_EXPORTS = {
    "Workbook",
    "Worksheet",
    "WriteOnlyWorksheet",
    "WriteOnlyCell",
    "ReadOnlyCell",
    "ReadOnlyWorksheet",
    "Cell",
    "MergedCell",
    "CellRange",
    "Chartsheet",
    "MultiCellRange",
    "DefinedNameList",
    "DocumentProperties",
    "ColumnDimension",
    "RowDimension",
    "Dimension",
    "DimensionHolder",
    "SheetFormatProperties",
    "SheetProperties",
    "SheetView",
    "NamedStyle",
    "NamedStyleList",
    "Table",
    "TableColumn",
    "TableStyleInfo",
    "Pane",
    "Selection",
    "Outline",
    "WorkbookSecurity",
    "CalcProperties",
    "BookView",
    "AutoFilter",
    "EditabilityIssue",
    "load_workbook",
}


def __getattr__(name: str) -> Any:
    if name in _WORKBOOK_EXPORTS:
        from . import workbook as _workbook

        value = getattr(_workbook, name)
        globals()[name] = value
        return value
    raise AttributeError(f"module {__name__!r} has no attribute {name!r}")


__all__ = [
    "XlspyError",
    "InvalidFileError",
    "UnsupportedFeatureError",
    "XlsbWriter",
    "XlsxWriter",
    "XlsbUpdater",
    "XlsxUpdater",
    "XlsmUpdater",
    "ExcelReader",
    "F",
    "Style",
    "StyleArray",
    "Font",
    "PatternFill",
    "GradientFill",
    "Stop",
    "Side",
    "Border",
    "Alignment",
    "Protection",
    "Color",
    "FormatObject",
    "DifferentialStyle",
    "CellIsRule",
    "FormulaRule",
    "IconSetRule",
    "ColorScaleRule",
    "DataBarRule",
    "TopBottomRule",
    "AboveAverageRule",
    "TextRule",
    "DuplicateRule",
    "TimePeriodRule",
    "BlanksRule",
    "ExcelTable",
    "Chart",
    "LoadedChart",
    "ChartSeries",
    "ChartAxis",
    "ChartLegend",
    "ChartMarker",
    "DataLabels",
    "ExternalLink",
    "IgnoredError",
    "ErrorBars",
    "Trendline",
    "Formula",
    "ArrayFormula",
    "DataTableFormula",
    "Comment",
    "ThreadedComment",
    "DefinedName",
    "SheetProtection",
    "WorkbookProtection",
    "DataValidation",
    "Hyperlink",
    "Image",
    "Shape",
    "Slicer",
    "PivotSlicer",
    "Timeline",
    "LoadedPivotSlicer",
    "LoadedTimeline",
    "SparklineGroup",
    "PivotTable",
    "PivotValue",
    "LoadedPivotTable",
    "LoadedPivotField",
    "CellRichText",
    "TextBlock",
    "InlineFont",
    "Group",
    "PageMargins",
    "SheetOptions",
    "PrintSettings",
    "dataframe_to_rows",
    "iter_dataframes",
    "read_dataframe",
    "register_pandas",
    "to_xlsx",
    "to_xlsb",
    "Workbook",
    "Worksheet",
    "WriteOnlyWorksheet",
    "WriteOnlyCell",
    "ReadOnlyCell",
    "ReadOnlyWorksheet",
    "Cell",
    "MergedCell",
    "CellRange",
    "Chartsheet",
    "MultiCellRange",
    "DefinedNameList",
    "DocumentProperties",
    "ColumnDimension",
    "RowDimension",
    "Dimension",
    "DimensionHolder",
    "SheetFormatProperties",
    "SheetProperties",
    "SheetView",
    "NamedStyle",
    "NamedStyleList",
    "Table",
    "TableColumn",
    "TableStyleInfo",
    "Pane",
    "Selection",
    "Outline",
    "WorkbookSecurity",
    "CalcProperties",
    "BookView",
    "AutoFilter",
    "EditabilityIssue",
    "load_workbook",
]
