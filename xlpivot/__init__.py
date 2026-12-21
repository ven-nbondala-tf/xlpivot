"""xlpivot: native, interactive Excel pivot tables for workbooks built with openpyxl."""

from xlpivot.api import PivotInfo, add, save
from xlpivot.check import CheckReport, PivotReport, check
from xlpivot.errors import PivotError, PivotValidationError, UnsupportedPivotFeature

__version__ = "0.1.0.dev0"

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
    "save",
]
