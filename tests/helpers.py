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


def pivot_numbers(
    rows_data: list[list[Any]],
    rows: list[str],
    columns: list[str],
    values: list[tuple[str, str]],
    *,
    subtotals: bool | dict[str, bool] = True,
    grand_total_row: bool = True,
    grand_total_column: bool = True,
    head: list[str] | None = None,
) -> list[float]:
    """Every number a pivot shows, worked out with pandas from the test data alone.

    This does not use xlpivot, so it is an independent source for the expected numbers.
    """
    import pandas as pd

    df = pd.DataFrame(rows_data, columns=head or HEAD)
    for f in (*rows, *columns):
        df[f] = df[f].astype(object).where(df[f].notna(), "(blank)")
    how = {"sum": "sum", "average": "mean", "count": "count", "min": "min", "max": "max"}

    def on(field: str) -> bool:
        return subtotals.get(field, True) if isinstance(subtotals, dict) else bool(subtotals)

    def prefixes(fields: list[str]) -> list[tuple[Any, ...]]:
        """Every row or column prefix that shows numbers, from the data alone."""
        if not fields:
            return [()]
        out: list[tuple[Any, ...]] = []

        def walk(prefix: tuple[Any, ...], frame: Any) -> None:
            depth = len(prefix)
            for v in frame[fields[depth]].unique():
                sub = frame[frame[fields[depth]] == v]
                key = (*prefix, v)
                if depth == len(fields) - 1 or on(fields[depth]):
                    out.append(key)
                if depth < len(fields) - 1:
                    walk(key, sub)

        walk((), df)
        return out

    rps = prefixes(rows) + ([()] if grand_total_row and rows else [])
    cps = prefixes(columns) + ([()] if columns and grand_total_column else [])
    found: list[float] = []
    for rp in rps:
        for cp in cps:
            sel = df
            for f, v in (*zip(rows, rp, strict=False), *zip(columns, cp, strict=False)):
                sel = sel[sel[f] == v]
            if len(sel):
                found += [float(sel[f].agg(how[h])) for f, h in values]
    return sorted(found)
