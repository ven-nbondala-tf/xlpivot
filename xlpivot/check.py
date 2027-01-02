"""``xlpivot.check``: list the pivots in a file and compare the stored values with the source."""

from __future__ import annotations

import dataclasses
import datetime as dt
import io
import math
import os
import posixpath
import re
import shlex
import warnings
import zipfile
from dataclasses import dataclass, field
from typing import Any
from xml.etree import ElementTree as ET

import openpyxl
from openpyxl.utils import get_column_letter, range_boundaries

from xlpivot.compute import compute, sort_key
from xlpivot.dashboard import tile_target
from xlpivot.errors import PivotError, PivotFileError, PivotValidationError
from xlpivot.grouping import LEVELS, apply_group, check_levels
from xlpivot.model import PivotSpec, check_layout
from xlpivot.source import read_source, rows_with_data

_SHOW_BACK: dict[str, str | None] = {
    "normal": None,
    "percentOfTotal": "percent_of_total",
    "percentOfCol": "percent_of_column",
    "percentOfRow": "percent_of_row",
}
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
    formulas: list[str] = field(default_factory=list)  # GETPIVOTDATA cells that disagree
    problems: list[str] = field(default_factory=list)  # slicer fields without items: no Excel
    notes: list[str] = field(default_factory=list)  # about the file: charts or slicers lost

    @property
    def warnings(self) -> list[str]:
        """The notes of every pivot, each starting with the pivot's name."""
        return [*self.notes, *(f"{p.name}: {n}" for p in self.pivots for n in p.notes)]

    @property
    def ok(self) -> bool:
        """True when every pivot was checked and its stored values are current."""
        return (
            all(p.status == "current" for p in self.pivots)
            and not self.formulas
            and not self.problems
        )

    def __str__(self) -> str:
        if not self.pivots:
            return "\n".join([f"{self.path}: no pivot tables found.", *self.notes])
        lines = [f"{self.path}: {len(self.pivots)} pivot table(s)"]
        for p in self.pivots:
            lines.append(f"- {p.name} on {p.sheet} at {p.location}, source {p.source}: {p.status}")
            lines += [f"    {d}" for d in p.differences[:10]]
            if len(p.differences) > 10:
                lines.append(f"    and {len(p.differences) - 10} more differences")
            lines += [f"    note: {n}" for n in p.notes]
        lines += [f"- {problem}" for problem in self.formulas]
        lines += [f"- {problem}" for problem in self.problems]
        lines += [f"note: {note}" for note in self.notes]
        return "\n".join(lines)


def _load(source: Any, **kwargs: Any) -> Any:
    """``openpyxl.load_workbook`` without its note about the slicer list, which xlpivot keeps.

    openpyxl says it will remove the slicer extension when it re-saves. xlpivot never re-saves
    with openpyxl: it reads the file here and writes its own parts, so the note is misleading.
    """
    with warnings.catch_warnings():
        warnings.filterwarnings("ignore", message="Slicer List extension")
        return openpyxl.load_workbook(source, **kwargs)


class _NotChecked(Exception):
    pass


def _targets(z: _Archive, part: str) -> dict[str, tuple[str, str]]:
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
    """Report whether the values stored in each pivot are current.

    The stored values are the numbers in the pivot's cells. They are compared with a fresh
    calculation from the source data. A pivot in a shape xlpivot cannot calculate is listed as
    "not checked", with the reason. The file is only read, never changed.

    Parameters
    ----------
    path : str or os.PathLike
        The .xlsx file to check.

    Returns
    -------
    CheckReport
        ``path`` and one ``PivotReport`` per pivot (``name``, ``sheet``, ``location``, ``source``,
        ``status``, ``differences`` and ``notes``). ``status`` is ``"current"``, ``"stale"`` or
        ``"not checked"``. ``ok`` is True when every pivot is current. ``print(report)`` gives a
        readable summary.

    Raises
    ------
    PivotFileError
        The file cannot be read as an .xlsx workbook.

    Examples
    --------
    >>> report = xlpivot.check("report.xlsx")  # doctest: +SKIP
    >>> report.ok  # doctest: +SKIP
    True
    """
    path = os.fspath(path)
    reports: list[PivotReport] = []
    with _Archive(path) as z:
        wb_part = "xl/workbook.xml"
        wb_rels = _targets(z, wb_part)
        sheets = [
            (s.get("name", ""), wb_rels[s.get(_R + "id", "")][1])
            for s in ET.fromstring(z.read(wb_part)).iter(_M + "sheet")
        ]
        found = _pivot_parts(z, sheets)
        notes = _lost_contents(z)
        if not found:
            return CheckReport(path, [], notes=notes)
        raw = _without_pivots(z)
        # openpyxl spends most of its time reading pivot caches, which are not needed here.
        values = _load(io.BytesIO(raw), data_only=True)
        formula_sheets = {
            name for name, part in sheets if re.search(rb"<f[ >/]", z.read(part)) is not None
        }
        loaded: dict[str, Any] = {}

        def stored() -> Any:
            if "wb" not in loaded:
                loaded["wb"] = _load(io.BytesIO(raw))
            return loaded["wb"]

        try:
            problems = _slicer_problems(z, [part for _, part in found])
        except ET.ParseError:
            problems = []  # a part that is not XML is reported by the pivot's own check
        sources: dict[str, Any] = {}
        for sheet, part in found:
            reports.append(_check_one(z, sheet, part, (stored, formula_sheets), values, sources))
    command = f"xlpivot refresh {shlex.quote(path)}"
    for item in reports:
        item.notes = [n.replace("xlpivot refresh FILE", command) for n in item.notes]
    return CheckReport(
        path,
        reports,
        _check_formulas(reports, formula_sheets, stored, values),
        problems,
        notes,
    )


def _lost_contents(z: _Archive) -> list[str]:
    """A note when the file has fewer charts or slicers than xlpivot saved it with.

    xlpivot stores the counts in a custom document property. A plain openpyxl load and save
    keeps the property and drops the slicers and rewrites the charts.
    """
    names = z.namelist()
    if "docProps/custom.xml" not in names:
        return []
    try:
        props = ET.fromstring(z.read("docProps/custom.xml"))
    except ET.ParseError:
        return []
    found = None
    for prop in props:
        if prop.get("name") == "xlpivot-contents":
            found = re.fullmatch(r"charts=(\d+);slicers=(\d+)", "".join(prop.itertext()).strip())
    if not found:
        return []
    want_charts, want_slicers = int(found.group(1)), int(found.group(2))
    charts = sum(1 for n in names if re.fullmatch(r"xl/charts/chart\d+\.xml", n))
    slicers = sum(1 for n in names if re.fullmatch(r"xl/slicerCaches/slicerCache\d+\.xml", n))
    if charts >= want_charts and slicers >= want_slicers:
        return []
    return [
        f"xlpivot saved this file with {want_charts} chart(s) and {want_slicers} slicer(s), and it "
        f"has {charts} and {slicers} now. Loading and saving a file with openpyxl drops slicers "
        "and charts. Rebuild it with xlpivot build, or change it with xlpivot refresh."
    ]


def _slicer_problems(z: _Archive, table_parts: list[str]) -> list[str]:
    """Slicer fields that a connected pivot table has no item list for.

    A slicer points into the items of its field in every pivot it is connected to. Without the
    list Excel says the file has a problem and cannot open it. Each part is parsed once.
    """
    from xlpivot.patch import extension_id  # patch imports this module

    names = z.namelist()
    slicers = [n for n in names if n.startswith("xl/slicerCaches/") and n.endswith(".xml")]
    if not slicers:
        return []
    caches: dict[str, list[str]] = {}
    for part in (
        n for n in names if re.fullmatch(r"xl/pivotCache/pivotCacheDefinition\d+\.xml", n)
    ):
        raw = z.read(part)
        ident = extension_id(raw)
        if ident:
            caches[ident] = [f.get("name", "") for f in ET.fromstring(raw).iter(_M + "cacheField")]
    # pivot name -> one flag per pivotField: does it list items?
    tables: dict[str, list[bool]] = {}
    for part in table_parts:
        root = ET.fromstring(z.read(part))
        fields = root.find(_M + "pivotFields")
        tables[root.get("name", "")] = [
            f.find(_M + "items") is not None for f in (fields if fields is not None else [])
        ]
    out: list[str] = []
    for name in slicers:
        root = ET.fromstring(z.read(name))
        labels = None
        for node in root.iter():
            if node.tag.rsplit("}", 1)[-1] == "tabular":
                labels = caches.get(node.get("pivotCacheId", ""))
        field_name = root.get("sourceName", "")
        if labels is None or field_name not in labels:
            continue  # a grouped date such as Months (Date) has its own level field
        index = labels.index(field_name)
        seen: set[str] = set()
        for node in root.iter():
            if node.tag.rsplit("}", 1)[-1] != "pivotTable":
                continue
            pivot = node.get("name", "")
            if pivot in seen or pivot not in tables:
                continue
            seen.add(pivot)
            listed = tables[pivot]
            if index < len(listed) and not listed[index]:
                out.append(
                    f"slicer field {field_name} has no items on pivot {pivot}; "
                    "Excel can't open this file. Run xlpivot refresh on it, or rebuild it."
                )
    return out


def _check_formulas(
    reports: list[PivotReport], formula_sheets: set[str], stored: Any, values: Any
) -> list[str]:
    """Compare each KPI tile, a GETPIVOTDATA of a whole pivot, with the pivot it reads."""
    if not formula_sheets:
        return []
    problems: list[str] = []
    formulas = stored()
    for name in sorted(formula_sheets):
        if name not in formulas.sheetnames:
            continue
        # only the cells the file holds, so a sparse sheet costs no more than its size
        for _position, cell in sorted(formulas[name]._cells.items()):
            found = tile_target(cell.value[1:]) if isinstance(cell.value, str) else None
            if not found:
                continue
            caption, sheet, anchor = found
            where = f"{name}!{cell.coordinate}"
            target = next(
                (p for p in reports if p.sheet == sheet and p.location.split(":")[0] == anchor),
                None,
            )
            if target is None:
                problems.append(f"{where} reads a pivot at {sheet}!{anchor}, and there is none.")
                continue
            if target.status != "current":
                continue  # the pivot is reported on its own
            first, last = target.location.split(":")
            c0, r0, c1, r1 = range_boundaries(f"{first}:{last}")
            ws = values[sheet]
            column = next(
                (
                    c
                    for c in range(c0, c1 + 1)
                    for r in range(r0, r0 + 2)
                    if ws.cell(r, c).value == caption
                ),
                None,
            )
            if column is None:
                problems.append(
                    f"{where} asks the pivot {target.name!r} for {caption!r}, "
                    "which it does not show."
                )
                continue
            expected = ws.cell(r1, column).value
            cached = values[name][cell.coordinate].value
            if not _same(cached, expected):
                problems.append(
                    f"{where} holds {_show(cached)} but the pivot {target.name!r} "
                    f"gives {_show(expected)} for {caption!r}."
                )
    return problems


def _pivot_parts(z: _Archive, sheets: list[tuple[str, str]]) -> list[tuple[str, str]]:
    """The (sheet name, pivot table part) pairs of a workbook."""
    found: list[tuple[str, str]] = []
    for name, part in sheets:
        for _, (kind, target) in _targets(z, part).items():
            if kind.endswith("/pivotTable"):
                found.append((name, target))
    return found


MAX_UNPACKED = 2_000_000_000  # bytes, for everything read from one file
MAX_PART = 500_000_000  # bytes, for one part


class _Archive:
    """A zip file that refuses duplicate names and counts the bytes it really unpacks."""

    def __init__(self, path: str) -> None:
        try:
            self._zip = zipfile.ZipFile(path)
        except zipfile.BadZipFile as why:
            raise PivotFileError(
                f"{path} is not an Excel workbook (.xlsx). It is empty or not a zip file."
            ) from why
        except IsADirectoryError as why:
            raise PivotFileError(f"{path} is a folder, not an Excel workbook (.xlsx).") from why
        names = self._zip.namelist()
        if len(names) != len(set(names)):
            raise PivotValidationError("The file has two parts with the same name.")
        for info in self._zip.infolist():
            if info.compress_type not in (zipfile.ZIP_STORED, zipfile.ZIP_DEFLATED):
                raise PivotValidationError(
                    "The file uses a compression method that Excel files do not use."
                )
        if sum(i.file_size for i in self._zip.infolist()) > MAX_UNPACKED:
            raise PivotValidationError("The file unpacks to more than 2 GB, so it is not checked.")
        self.used = 0

    def __enter__(self) -> _Archive:
        return self

    def __exit__(self, *_: object) -> None:
        self._zip.close()

    def namelist(self) -> list[str]:
        return self._zip.namelist()

    def read(self, name: str) -> bytes:
        chunks: list[bytes] = []
        size = 0
        with self._zip.open(name) as handle:
            while chunk := handle.read(65_536):
                size += len(chunk)
                self.used += len(chunk)
                if size > MAX_PART or self.used > MAX_UNPACKED:
                    raise PivotValidationError(
                        "The file unpacks to more than 2 GB, so it is not checked."
                    )
                chunks.append(chunk)
        return b"".join(chunks)


def _without_pivots(z: _Archive) -> bytes:
    """The same workbook with its pivot parts removed, so that it loads quickly."""
    for prefix, uri in _NAMESPACES.items():
        ET.register_namespace(prefix, uri)
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as target:
        for name in z.namelist():
            if name.startswith(("xl/pivotTables/", "xl/pivotCache/")):
                continue
            data = z.read(name)
            if name == "xl/workbook.xml":
                root = ET.fromstring(data)
                for node in root.findall(_M + "pivotCaches"):
                    root.remove(node)
                data = ET.tostring(root, xml_declaration=True, encoding="UTF-8")
            elif name.startswith("xl/worksheets/_rels/") and name.endswith(".rels"):
                root = ET.fromstring(data)
                for rel in list(root):
                    if rel.get("Type", "").endswith("/pivotTable"):
                        root.remove(rel)
                data = ET.tostring(root, xml_declaration=True, encoding="UTF-8")
            target.writestr(name, data)
    return out.getvalue()


_NAMESPACES = {
    "": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
    "x15": "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main",
    "xr": "http://schemas.microsoft.com/office/spreadsheetml/2014/revision",
    "x14ac": "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac",
}


def _check_one(
    z: _Archive, sheet: str, part: str, stored: Any, values: Any, sources: dict[str, Any]
) -> PivotReport:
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
        if cache_parts[0] not in sources:
            sources[cache_parts[0]] = _load_source(cache, stored, values)
        source = sources[cache_parts[0]]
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

    more = _rows_below(cache, source, values, sources, cache_parts[0])
    if more:
        report.notes.append(
            f"The source has {more} more row{'s' if more != 1 else ''} below its saved range "
            f"{report.source.split('!')[-1]}. Run `xlpivot refresh FILE` (or xlpivot.refresh in "
            f"Python) to include {'it' if more == 1 else 'them'}."
        )
    c0, r0, c1, r1 = range_boundaries(ref)
    last = f"{get_column_letter(c0 + layout.width - 1)}{r0 + layout.height - 1}"
    want = f"{get_column_letter(c0)}{r0}:{last}"
    if want != ref:
        report.differences.append(f"The pivot area should be {want}, the file says {ref}.")
    ws = values[sheet]
    found_any = False
    heads = {*spec.rows, *spec.columns, "Values", "Total"}
    for i, line in enumerate(layout.grid):
        for j, expected in enumerate(line):
            actual = ws.cell(r0 + i, c0 + j).value
            found_any = found_any or actual is not None
            legacy = (
                spec.layout != "compact"
                and i < layout.first_data_row
                and (
                    actual in ("Row Labels", "Column Labels")
                    or (actual is None and expected in heads)
                )
            )  # header captions written by xlpivot before 0.13 are cosmetic
            if not legacy and not _same(actual, expected):
                where = f"{get_column_letter(c0 + j)}{r0 + i}"
                report.differences.append(
                    f"{where}: stored {_show(actual)}, source gives {_show(expected)}."
                )
    if not found_any:
        report.notes.append(
            "The cells hold no values. Excel fills them when the pivot is refreshed."
        )
    if report.differences and _repeats_lost(spec, source, ws, c0, r0, layout):
        report.differences.clear()
        report.notes.append(
            "Not checked: repeated item labels were removed when the file was saved again, "
            "probably by openpyxl."
        )
        return report
    report.status = "stale" if report.differences else "current"
    return report


def _rows_below(cache: ET.Element, source: Any, values: Any, memo: dict[str, Any], key: str) -> int:
    """How many rows of data continue directly under a worksheet range source."""
    src = cache.find(f"{_M}cacheSource/{_M}worksheetSource")
    if src is None or src.get("name"):
        return 0
    if f"{key}#below" not in memo:
        c0, r0, c1, r1 = source.bounds
        rows = rows_with_data(values[source.sheet], c0, c1, r1)
        n = 0
        while r1 + 1 + n in rows:
            n += 1
        memo[f"{key}#below"] = n
    return int(memo[f"{key}#below"])


def _repeats_lost(spec: PivotSpec, source: Any, ws: Any, c0: int, r0: int, layout: Any) -> bool:
    """True when the cells match the same pivot with repeated item labels turned on."""
    if spec.repeat_labels or spec.layout == "compact" or len(spec.rows) < 2:
        return False
    again = compute(dataclasses.replace(spec, repeat_labels=True), source, 10**6)
    return all(
        _same(ws.cell(r0 + i, c0 + j).value, expected)
        for i, line in enumerate(again.grid)
        for j, expected in enumerate(line)
    )


def _show(value: Any) -> str:
    """A value for a message: dates as ISO text, everything else as Python shows it."""
    if isinstance(value, dt.datetime):
        if value.time() == dt.time(0):
            return value.date().isoformat()
        return value.strftime("%Y-%m-%d %H:%M" + (":%S" if value.second else ""))
    if isinstance(value, dt.date):
        return value.isoformat()
    return repr(value)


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


def _read_group(cache: ET.Element) -> tuple[str, tuple[str, ...]] | None:
    """The date field and levels Excel grouped in this cache, or None when nothing is grouped."""
    fields = list(cache.iter(_M + "cacheField"))
    names = [f.get("name", "") for f in fields]
    found: list[tuple[str, str]] = []
    for f in fields:
        fg = f.find(_M + "fieldGroup")
        if fg is None or fg.get("base") is None:
            continue
        rp = fg.find(_M + "rangePr")
        by = rp.get("groupBy") if rp is not None else None
        base = int(fg.get("base", "0"))
        if by not in LEVELS or fg.get("par") is not None or not 0 <= base < len(names):
            raise _NotChecked("a field is grouped in a way xlpivot does not model")
        found.append((names[base], str(by)))
    if not found:
        return None
    if len({name for name, _ in found}) > 1:
        raise _NotChecked("more than one date field is grouped")
    return found[0][0], check_levels(found[0][0], [level for _, level in found])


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
    grouped = _read_group(cache)
    if grouped is not None:
        apply_group(source, grouped[0], grouped[1])
    load, formula_sheets = stored
    if source.sheet not in formula_sheets:
        return source
    c0, r0, c1, r1 = source.bounds
    formulas = load()[source.sheet]
    for row in range(r0 + 1, r1 + 1):
        for col in range(c0, c1 + 1):
            if formulas.cell(row, col).data_type == "f" and sheet.cell(row, col).value is None:
                raise _NotChecked("the source has formulas with no saved results")
    return source


def _kids(node: ET.Element | None) -> list[ET.Element]:
    return [] if node is None else list(node)


class _DateItem(str):
    """A date item of the cache. It orders as text, and ``_read_selection`` turns it back into
    a date."""


def _shared_value(node: ET.Element) -> Any:
    """A shared item as a Python value, for ordering."""
    tag = node.tag.removeprefix(_M)
    raw = node.get("v")
    if tag == "n" and raw is not None:
        return float(raw)
    if tag == "d" and raw is not None:
        return _DateItem(raw)
    if tag == "s" and raw is not None:
        return raw
    if tag == "b" and raw is not None:
        return raw == "1"
    return None


def _plain_value_scope(scope: ET.Element) -> bool:
    """True for the one sort-by-value shape Excel wrote in the references: the first value."""
    areas = list(scope)
    refs = [r for a in areas for rs in a for r in rs]
    return (
        len(areas) == 1
        and areas[0].get("fieldPosition", "0") == "0"
        and len(refs) == 1
        and refs[0].get("field") == "4294967294"
        and [x.get("v") for x in refs[0]] == ["0"]
    )


def _read_selection(
    root: ET.Element, names: list[str], shared: list[list[Any]]
) -> tuple[tuple[tuple[str, tuple[Any, ...]], ...], tuple[tuple[str, tuple[Any, ...]], ...]]:
    """The chosen filter values and the hidden items, as the file stores them."""
    selected: list[tuple[str, tuple[Any, ...]]] = []
    hidden: list[tuple[str, tuple[Any, ...]]] = []
    page_items = {
        int(pg.get("fld", "0")): pg.get("item") for pg in _kids(root.find(_M + "pageFields"))
    }
    for index, pf in enumerate(_kids(root.find(_M + "pivotFields"))):
        listed = [i for i in pf.iter(_M + "item") if i.get("t") in (None, "data")]
        hides = [int(i.get("x", "0")) for i in listed if i.get("h") == "1"]
        values = shared[index] if index < len(shared) else []
        axis = pf.get("axis")

        def named(
            positions: list[int], index: int = index, values: list[Any] = values
        ) -> tuple[Any, ...]:
            found: list[Any] = []
            for x in positions:
                if x >= len(values):
                    raise _NotChecked(f"a chosen or hidden item of {names[index]!r} is unknown")
                item = values[x]
                found.append(
                    dt.datetime.fromisoformat(item) if isinstance(item, _DateItem) else item
                )
            return tuple(found)

        if axis == "axisPage":
            item = page_items.get(index)
            if item is not None:
                selected.append((names[index], named([int(listed[int(item)].get("x", "0"))])))
            elif hides:
                keep = [int(i.get("x", "0")) for i in listed if i.get("h") != "1"]
                selected.append((names[index], named(keep)))
        elif hides:
            if axis not in ("axisRow", "axisCol"):
                raise _NotChecked("the pivot hides items of a field that is not on an axis")
            hidden.append((names[index], named(hides)))
    return tuple(selected), tuple(hidden)


def _read_spec(root: ET.Element, cache: ET.Element) -> PivotSpec:
    names = [f.get("name", "") for f in cache.iter(_M + "cacheField")]

    def fields(tag: str) -> list[int]:
        box = root.find(_M + tag)
        return [] if box is None else [int(f.get("x", f.get("fld", "0"))) for f in box]

    cache_fields_early = list(cache.iter(_M + "cacheField"))
    shared_early = [
        [_shared_value(v) for v in _kids(f.find(_M + "sharedItems"))] for f in cache_fields_early
    ]
    selected, hidden = _read_selection(root, names, shared_early)
    if any(f.get("formula") for f in cache.iter(_M + "cacheField")):
        raise _NotChecked("the pivot uses calculated fields")
    for attr in (
        "grandTotalCaption",
        "missingCaption",
        "errorCaption",
    ):
        if root.get(attr):
            raise _NotChecked("a header was renamed")
    compact = root.get("compact", "1") != "0"
    if compact:
        form = "compact"
    else:
        form = "outline" if root.get("outline", "0") == "1" else "tabular"
    classic = root.get("gridDropZones") == "1"
    cache_fields = list(cache.iter(_M + "cacheField"))
    shared = [[_shared_value(v) for v in _kids(f.find(_M + "sharedItems"))] for f in cache_fields]
    for index, pf in enumerate(_kids(root.find(_M + "pivotFields"))):
        listed = [i for i in pf.iter(_M + "item") if i.get("t") is None]
        if any(i.get("n") for i in listed):
            raise _NotChecked("items were renamed")
        order = [int(i.get("x", "0")) for i in listed]
        kind = pf.get("sortType", "manual")
        scope = pf.find(_M + "autoSortScope")
        if kind != "manual" and pf.get("axis") == "axisPage":
            raise _NotChecked("a filter field is sorted")
        if scope is not None:
            if not _plain_value_scope(scope):
                raise _NotChecked("items are sorted by a value in a way xlpivot does not model")
        elif order and index < len(shared) and cache_fields[index].get("databaseField") != "0":
            expected = sorted(range(len(shared[index])), key=lambda j: sort_key(shared[index][j]))
            if kind == "descending":
                expected.reverse()
            if order != expected[: len(order)] or len(order) != len(expected):
                raise _NotChecked("the items are in a different order than xlpivot gives them")
    bottoms: set[bool] = set()
    fills: set[bool] = set()
    for pf in _kids(root.find(_M + "pivotFields")):
        if pf.get("axis") == "axisRow":
            field_compact = pf.get("compact", "1") != "0"
            field_outline = pf.get("outline", "1") != "0"
            if field_compact != compact or (not compact and field_outline != (form == "outline")):
                raise _NotChecked("the fields have a different layout from the table")
            bottoms.add(pf.get("subtotalTop") == "0")
            fills.add(
                any(
                    e.tag.endswith("}pivotField") and e.get("fillDownLabels") == "1"
                    for e in pf.iter()
                )
            )
        if pf.get("insertBlankRow") == "1":
            raise _NotChecked("the layout has blank rows")
    if len(bottoms) > 1 or len(fills) > 1:
        raise _NotChecked("the row fields differ in subtotal position or repeated labels")
    at_bottom = bool(bottoms and True in bottoms)
    repeat = bool(fills and True in fills)
    rows = [r for r in fields("rowFields") if r != -2]
    cols = [c for c in fields("colFields") if c != -2]
    pages = fields("pageFields")
    on_rows = root.get("dataOnRows") == "1"
    if (-2 in fields("rowFields")) != on_rows:
        raise _NotChecked("the values are placed in a way xlpivot does not model: values_on_rows")
    values: list[tuple[str, str]] = []
    shows: list[str | None] = []
    captions: list[str] = []
    data = root.find(_M + "dataFields")
    if data is None:
        raise _NotChecked("the pivot has no value fields")
    for d in data:
        how = _AGG.get(d.get("subtotal"))
        if how is None:
            raise _NotChecked(f"the {d.get('subtotal')!r} aggregation")
        shown = _SHOW_BACK.get(d.get("showDataAs", "normal"), "?")
        if shown == "?":
            raise _NotChecked("a value is shown as a running total, difference or rank")
        shows.append(shown)
        values.append((names[int(d.get("fld", "0"))], how))
        captions.append(d.get("name", ""))
    box = root.find(_M + "pivotFields")
    listed_fields = list(box) if box is not None else []
    off = frozenset(
        names[i]
        for i in (*rows[:-1], *cols[:-1])
        if i < len(listed_fields) and listed_fields[i].get("defaultSubtotal") == "0"
    )
    check_layout(rows, cols, len(values), pages, on_rows, form, classic)
    sorts: list[tuple[str, str, bool]] = []
    for index, pf in enumerate(_kids(root.find(_M + "pivotFields"))):
        kind = pf.get("sortType", "manual")
        if kind in ("ascending", "descending") and index in (*rows, *cols):
            sorts.append((names[index], kind, pf.find(_M + "autoSortScope") is not None))
    return PivotSpec(
        name=root.get("name", ""),
        rows=tuple(names[r] for r in rows),
        no_subtotals=off,
        values_on_rows=on_rows,
        shows=tuple(shows),
        group=_read_group(cache),
        layout=form,
        classic=classic,
        repeat_labels=repeat,
        subtotal_position="bottom" if (at_bottom or form == "tabular") else "top",
        columns=tuple(names[c] for c in cols),
        values=tuple(values),
        filters=tuple(names[p] for p in pages),
        grand_total_row=root.get("rowGrandTotals", "1") != "0",
        grand_total_column=root.get("colGrandTotals", "1") != "0",
        captions=tuple(captions),
        row_header=root.get("rowHeaderCaption") or "Row Labels",
        column_header=root.get("colHeaderCaption") or "Column Labels",
        sorts=tuple(sorts),
        selected=selected,
        hidden=hidden,
    )
