"""``xlpivot.check``: list the pivots in a file and compare the stored values with the source."""

from __future__ import annotations

import math
import os
import posixpath
import zipfile
from dataclasses import dataclass, field
from typing import Any
from xml.etree import ElementTree as ET

import openpyxl
from openpyxl.utils import get_column_letter, range_boundaries

from xlpivot.compute import compute
from xlpivot.errors import PivotError, PivotValidationError
from xlpivot.model import PivotSpec, check_layout
from xlpivot.source import read_source

_M = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
_R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
_AGG = {
    None: "sum",
    "sum": "sum",
    "count": "count",
    "average": "average",
    "min": "min",
    "max": "max",
}


@dataclass
class PivotReport:
    """The result for one pivot."""

    name: str
    sheet: str
    location: str
    source: str
    status: str  # "current", "stale" or "not checked"
    differences: list[str] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)


@dataclass
class CheckReport:
    """The result for one file."""

    path: str
    pivots: list[PivotReport]

    @property
    def ok(self) -> bool:
        """True when every pivot was checked and its stored values are current."""
        return all(p.status == "current" for p in self.pivots)

    def __str__(self) -> str:
        if not self.pivots:
            return f"{self.path}: no pivot tables found."
        lines = [f"{self.path}: {len(self.pivots)} pivot table(s)"]
        for p in self.pivots:
            lines.append(f"- {p.name} on {p.sheet} at {p.location}, source {p.source}: {p.status}")
            lines += [f"    {d}" for d in p.differences[:10]]
            if len(p.differences) > 10:
                lines.append(f"    and {len(p.differences) - 10} more differences")
            lines += [f"    note: {n}" for n in p.notes]
        return "\n".join(lines)


class _NotChecked(Exception):
    pass


def _targets(z: zipfile.ZipFile, part: str) -> dict[str, tuple[str, str]]:
    """Relationship id -> (type, resolved part name) for one part."""
    rels = posixpath.join(posixpath.dirname(part), "_rels", posixpath.basename(part) + ".rels")
    if rels not in z.namelist():
        return {}
    out: dict[str, tuple[str, str]] = {}
    for rel in ET.fromstring(z.read(rels)):
        target = rel.get("Target", "")
        base = (
            target[1:]
            if target.startswith("/")
            else posixpath.join(posixpath.dirname(part), target)
        )
        out[rel.get("Id", "")] = (rel.get("Type", ""), posixpath.normpath(base))
    return out


def check(path: str | os.PathLike[str]) -> CheckReport:
    """Report each pivot's name, source and location, and whether its stored values are current.

    The stored values are the numbers in the cells. They are compared with a fresh calculation
    from the source data. A pivot built in a layout xlpivot cannot calculate is listed as
    "not checked", with the reason.
    """
    path = os.fspath(path)
    reports: list[PivotReport] = []
    with zipfile.ZipFile(path) as z:
        wb_part = "xl/workbook.xml"
        wb_rels = _targets(z, wb_part)
        sheets = [
            (s.get("name", ""), wb_rels[s.get(_R + "id", "")][1])
            for s in ET.fromstring(z.read(wb_part)).iter(_M + "sheet")
        ]
        found: list[tuple[str, str]] = []
        for name, part in sheets:
            for _, (kind, target) in _targets(z, part).items():
                if kind.endswith("/pivotTable"):
                    found.append((name, target))
        if not found:
            return CheckReport(path, [])
        stored = openpyxl.load_workbook(path)
        values = openpyxl.load_workbook(path, data_only=True)
        for sheet, part in found:
            reports.append(_check_one(z, sheet, part, stored, values))
    return CheckReport(path, reports)


def _check_one(z: zipfile.ZipFile, sheet: str, part: str, stored: Any, values: Any) -> PivotReport:
    root = ET.fromstring(z.read(part))
    name = root.get("name", part)
    loc = root.find(_M + "location")
    ref = loc.get("ref", "") if loc is not None else ""
    report = PivotReport(name, sheet, ref, "unknown", "not checked")
    try:
        cache_parts = [
            t for _, (k, t) in _targets(z, part).items() if k.endswith("CacheDefinition")
        ]
        if not cache_parts:
            raise _NotChecked("the pivot has no cache definition")
        cache = ET.fromstring(z.read(cache_parts[0]))
        report.source = _describe_source(cache)
        spec = _read_spec(root, cache)
        source = _load_source(cache, stored, values)
        layout = compute(spec, source, 10**6)
    except _NotChecked as why:
        report.notes.append(f"Not checked: {why}.")
        return report
    except PivotValidationError as why:
        report.status = "stale"
        report.notes.append(f"The source no longer fits this pivot: {why}")
        return report
    except PivotError as why:
        report.notes.append(f"Not checked: {why}")
        return report

    c0, r0, c1, r1 = range_boundaries(ref)
    last = f"{get_column_letter(c0 + layout.width - 1)}{r0 + layout.height - 1}"
    want = f"{get_column_letter(c0)}{r0}:{last}"
    if want != ref:
        report.differences.append(f"The pivot area should be {want}, the file says {ref}.")
    ws = stored[sheet]
    found_any = False
    for i, line in enumerate(layout.grid):
        for j, expected in enumerate(line):
            actual = ws.cell(r0 + i, c0 + j).value
            found_any = found_any or actual is not None
            if not _same(actual, expected):
                where = f"{get_column_letter(c0 + j)}{r0 + i}"
                report.differences.append(f"{where}: stored {actual!r}, source gives {expected!r}.")
    if not found_any:
        report.notes.append(
            "The cells hold no values. Excel fills them when the pivot is refreshed."
        )
    report.status = "stale" if report.differences else "current"
    return report


def _same(actual: Any, expected: Any) -> bool:
    if isinstance(actual, (int, float)) and isinstance(expected, (int, float)):
        return math.isclose(actual, expected, rel_tol=1e-9, abs_tol=1e-9)
    return bool(actual == expected)


def _describe_source(cache: ET.Element) -> str:
    src = cache.find(f"{_M}cacheSource/{_M}worksheetSource")
    kind = cache.find(_M + "cacheSource")
    if src is None:
        return f"{kind.get('type') if kind is not None else 'unknown'} source"
    if src.get("name"):
        return f"table {src.get('name')}"
    return f"{src.get('sheet')}!{src.get('ref')}"


def _load_source(cache: ET.Element, stored: Any, values: Any) -> Any:
    src = cache.find(f"{_M}cacheSource/{_M}worksheetSource")
    kind = cache.find(_M + "cacheSource")
    if kind is None or kind.get("type") != "worksheet" or src is None:
        raise _NotChecked("the source is not a worksheet range or table")
    try:
        if src.get("name"):
            source = read_source(src.get("name"), values)
            sheet = values[source.sheet]
        else:
            if not src.get("sheet") or src.get(_R + "id"):
                raise _NotChecked("the source is in another file")
            sheet = values[src.get("sheet")]
            source = read_source((sheet, src.get("ref", "")), values)
    except KeyError:
        raise PivotValidationError(f"the source sheet {src.get('sheet')!r} is missing") from None
    c0, r0, c1, r1 = source.bounds
    formulas = stored[source.sheet]
    for row in range(r0 + 1, r1 + 1):
        for col in range(c0, c1 + 1):
            if formulas.cell(row, col).data_type == "f" and sheet.cell(row, col).value is None:
                raise _NotChecked("the source has formulas with no saved results")
    return source


def _read_spec(root: ET.Element, cache: ET.Element) -> PivotSpec:
    names = [f.get("name", "") for f in cache.iter(_M + "cacheField")]

    def fields(tag: str) -> list[int]:
        box = root.find(_M + tag)
        return [] if box is None else [int(f.get("x", f.get("fld", "0"))) for f in box]

    for pf in root.iter(_M + "item"):
        if pf.get("h") == "1":
            raise _NotChecked("the pivot hides some items")
    page = root.find(_M + "pageFields")
    if page is not None:
        for pg in page:
            if pg.get("item") is not None:
                raise _NotChecked("a filter field has one item selected")
    if any(f.get("formula") for f in cache.iter(_M + "cacheField")):
        raise _NotChecked("the pivot uses calculated fields")
    if root.get("dataOnRows") == "1":
        raise _NotChecked("the values are laid out down the rows")
    for attr in ("rowHeaderCaption", "colHeaderCaption"):
        if root.get(attr):
            raise _NotChecked("a header was renamed")
    if root.get("compact") == "0" or root.get("outline") == "0":
        raise _NotChecked("the layout is not the compact one")
    for pf in root.iter(_M + "pivotField"):
        if pf.get("compact") == "0" or pf.get("outline") == "0":
            raise _NotChecked("the layout is not the compact one")
        if pf.get("sortType", "manual") not in ("manual", "ascending"):
            raise _NotChecked("items are sorted in descending order")
        if pf.get("subtotalTop") == "0" or pf.get("insertBlankRow") == "1":
            raise _NotChecked("the layout has subtotals at the bottom or blank rows")
    rows = fields("rowFields")
    if -2 in rows:
        raise _NotChecked("the values are laid out down the rows")
    cols = [c for c in fields("colFields") if c != -2]
    pages = fields("pageFields")
    if not rows:
        raise _NotChecked("the pivot has no row field")
    values: list[tuple[str, str]] = []
    captions: list[str] = []
    data = root.find(_M + "dataFields")
    if data is None:
        raise _NotChecked("the pivot has no value fields")
    for d in data:
        how = _AGG.get(d.get("subtotal"))
        if how is None:
            raise _NotChecked(f"the {d.get('subtotal')!r} aggregation")
        if d.get("showDataAs", "normal") != "normal":
            raise _NotChecked("a value is shown as a percentage or running total")
        values.append((names[int(d.get("fld", "0"))], how))
        captions.append(d.get("name", ""))
    box = root.find(_M + "pivotFields")
    outer = list(box)[rows[0]] if box is not None else None
    subtotals = not (len(rows) == 2 and outer is not None and outer.get("defaultSubtotal") == "0")
    check_layout(rows, cols, len(values), pages, subtotals)
    return PivotSpec(
        name=root.get("name", ""),
        rows=tuple(names[r] for r in rows),
        subtotals=subtotals,
        columns=tuple(names[c] for c in cols),
        values=tuple(values),
        filters=tuple(names[p] for p in pages),
        grand_total_row=root.get("rowGrandTotals", "1") != "0",
        grand_total_column=root.get("colGrandTotals", "1") != "0",
        captions=tuple(captions),
    )
