"""Writers for the pivot parts of an .xlsx package, based on what Excel itself writes."""

from __future__ import annotations

import datetime as dt
from typing import Any

MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
HEADER = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'

# The version numbers Excel wrote into the reference files used to design this writer.
CREATED_VERSION = "8"
REFRESHED_VERSION = "8"
MIN_REFRESHABLE_VERSION = "3"

_ESCAPES = {
    "&": "&amp;",
    "<": "&lt;",
    ">": "&gt;",
    '"': "&quot;",
    "\n": "&#10;",
    "\r": "&#13;",
    "\t": "&#9;",
}


def esc(text: str) -> str:
    """Escape text for an XML attribute. Line breaks and tabs become character references."""
    return "".join(_ESCAPES.get(ch, ch) for ch in text)


def num(value: float | int) -> str:
    return str(value) if isinstance(value, int) else repr(value)


def date_text(value: dt.datetime) -> str:
    return value.replace(microsecond=0).isoformat()


def item(value: Any) -> str:
    """One cache item or one record value, in the form Excel writes it."""
    if value is None:
        return "<m/>"
    if isinstance(value, bool):
        return f'<b v="{int(value)}"/>'
    if isinstance(value, str):
        return f'<s v="{esc(value)}"/>'
    if isinstance(value, dt.datetime):
        return f'<d v="{date_text(value)}"/>'
    return f'<n v="{num(value)}"/>'


# Extension elements that Excel writes into every pivot. hideValuesRow stops Excel from adding
# an extra "Values" header row when it refreshes a pivot.
TABLE_EXT = (
    "<extLst>"
    '<ext xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"'
    ' uri="{962EF5D1-5CA2-4c93-8EF4-DBF5C05439D2}">'
    '<x14:pivotTableDefinition xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"'
    ' hideValuesRow="1"/></ext>'
    '<ext xmlns:xpdl="http://schemas.microsoft.com/office/spreadsheetml/2016/pivotdefaultlayout"'
    ' uri="{747A6164-185A-40DC-8AA5-F01512510D54}"><xpdl:pivotTableDefinition16/></ext>'
    "</extLst>"
)
CACHE_EXT = (
    "<extLst>"
    '<ext xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"'
    ' uri="{725AE2AE-9491-48be-B2B4-4EB974FC3084}"><x14:pivotCacheDefinition/></ext>'
    "</extLst>"
)
