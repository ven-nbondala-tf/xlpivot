"""xlpivot: native, interactive Excel pivot tables for workbooks built with openpyxl."""

from xlpivot.api import PivotInfo, add, save
from xlpivot.charts import add_chart
from xlpivot.check import CheckReport, PivotReport, check
from xlpivot.errors import (
    PivotError,
    PivotFileError,
    PivotValidationError,
    RefreshRefused,
    UnsupportedPivotFeature,
)
from xlpivot.frame import from_dataframe, from_spark
from xlpivot.refresh import PivotRefresh, RefreshReport, refresh
from xlpivot.report import ReportInfo, ReportSpecError, build_report
from xlpivot.slicers import add_slicer
from xlpivot.widths import autofit

__version__ = "0.18.2"

__all__ = [
    "CheckReport",
    "PivotError",
    "PivotFileError",
    "PivotInfo",
    "PivotRefresh",
    "PivotReport",
    "RefreshRefused",
    "ReportInfo",
    "ReportSpecError",
    "RefreshReport",
    "PivotValidationError",
    "UnsupportedPivotFeature",
    "__version__",
    "add",
    "add_chart",
    "add_slicer",
    "autofit",
    "build_report",
    "check",
    "from_dataframe",
    "from_spark",
    "refresh",
    "save",
]
