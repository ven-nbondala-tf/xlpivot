"""Shared test data and a normaliser for comparing pivot XML with Excel's own output."""

from __future__ import annotations

import re
from typing import Any

import openpyxl
from openpyxl.worksheet.table import Table

HEAD = ["Region", "Quarter", "Channel", "Product", "Revenue", "Units"]
BASE = [
    ["East", "Q1", "Online", "Widget", 100, 10],
    ["East", "Q1", "Store", "Gadget", 150, 12],
    ["East", "Q2", "Online", "Gadget", 200, 15],
    ["East", "Q2", "Store", "Widget", 120, 9],
    ["West", "Q1", "Online", "Widget", 300, 20],
    ["West", "Q1", "Store", "Gadget", 80, 6],
    ["West", "Q2", "Online", "Gadget", 250, 18],
    ["West", "Q2", "Store", "Widget", 170, 11],
    ["North", "Q1", "Online", "Gadget", 90, 7],
    ["North", "Q1", "Store", "Widget", 60, 5],
    ["North", "Q2", "Online", "Widget", 140, 10],
    ["North", "Q2", "Store", "Gadget", 110, 8],
]


def blanks() -> list[list[Any]]:
    rows = [list(r) for r in BASE]
    rows[1][0] = None
    rows[6][4] = None
    rows[9][0] = None
    rows[9][4] = None
    return rows


def mixed_codes() -> list[list[Any]]:
    rows = [list(r) for r in BASE]
    codes = [101, "A7", 205, "B2", 101, "A7", 205, "B2", 330, "C9", 330, "C9"]
    for row, code in zip(rows, codes, strict=True):
        row[0] = code
    return rows


def workbook(rows: list[list[Any]] | None = None, head: list[str] | None = None) -> Any:
    """A workbook with a Data sheet and an empty Summary sheet in front."""
    wb = openpyxl.Workbook()
    data = wb.active
    data.title = "Data"
    data.append(head or HEAD)
    for r in rows if rows is not None else BASE:
        data.append(r)
    wb.create_sheet("Summary", 0)
    return wb


def as_table(wb: Any, name: str = "SalesTable") -> None:
    ws = wb["Data"]
    ws.add_table(Table(displayName=name, ref=ws.dimensions))


_OPTIONAL = r'\s(xmlns:\w+|mc:Ignorable|xr:uid|refreshedBy|refreshedDate)="[^"]*"'


def normal(xml: bytes | str) -> str:
    """Drop the ids and dates Excel adds and xlpivot leaves out on purpose, and the white space."""
    s = xml.decode() if isinstance(xml, bytes) else xml
    s = re.sub(r"<\?xml[^>]*\?>\s*", "", s)
    s = re.sub(_OPTIONAL, "", s)
    s = re.sub(r"cacheId=\"\d+\"", 'cacheId="N"', s)
    s = re.sub(r'numFmtId="1[6-9]\d"', 'numFmtId="C"', s)  # custom ids depend on the workbook
    return re.sub(r">\s+<", "><", s).strip()
