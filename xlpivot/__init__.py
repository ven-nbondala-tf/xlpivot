"""xlpivot: native, interactive Excel pivot tables for workbooks built with openpyxl."""

from xlpivot.api import PivotInfo, add, save
from xlpivot.check import CheckReport, PivotReport, check
from xlpivot.errors import PivotError, PivotValidationError, UnsupportedPivotFeature
from xlpivot.frame import from_dataframe

__version__ = "0.2.1"

__all__ = [
    "CheckReport",
    "PivotError",
    "PivotInfo",
    "PivotReport",
    "PivotValidationError",
    "UnsupportedPivotFeature",
    "__version__",
    "add",
    "check",
    "from_dataframe",
    "save",
]
