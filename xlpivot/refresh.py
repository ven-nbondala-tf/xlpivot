"""Recalculate the pivots of an existing file from their current source, without Excel."""

from __future__ import annotations

import dataclasses
import os
import re
import shutil
import tempfile
import zipfile
from collections.abc import Sequence
from dataclasses import dataclass, field
from typing import Any
from xml.etree import ElementTree as ET

import openpyxl
import openpyxl.reader.drawings as _openpyxl_drawings
from openpyxl.styles.numbers import BUILTIN_FORMATS
from openpyxl.utils import get_column_letter, range_boundaries

from xlpivot.api import MAX_COLUMN, MAX_ROW, add
from xlpivot.check import (
    _M,
    _R,
    _Archive,
    _NotChecked,
    _pivot_parts,
    _read_spec,
    _targets,
)
from xlpivot.compute import compute
from xlpivot.errors import PivotError, PivotValidationError, RefreshRefused
from xlpivot.grouping import apply_group, level_name
from xlpivot.model import PivotSpec
from xlpivot.selection import reconcile
from xlpivot.source import read_source, rows_with_data

_UNSAFE = (
    ("xl/charts/", "charts"),
    ("xl/slicers/", "slicers"),
    ("xl/slicerCaches/", "slicers"),
    ("xl/timelines/", "timelines"),
    ("xl/timelineCaches/", "timelines"),
    ("xl/externalLinks/", "links to other workbooks"),
    ("xl/vbaProject.bin", "macros"),
)
_SHAPES = re.compile(rb"<(?:xdr:)?(?:sp|cxnSp|graphicFrame|grpSp)[ >]")


@dataclass
class PivotRefresh:
    """What happened to one pivot."""

    name: str
    sheet: str
    before: str  # location before
    after: str  # location after, the same as before when nothing was written
    status: str  # "refreshed" or "not refreshed"
    notes: list[str] = field(default_factory=list)


@dataclass
class RefreshReport:
    """The result for one file."""

    path: str
    out: str
    pivots: list[PivotRefresh]

    @property
    def ok(self) -> bool:
        """True when every pivot was refreshed."""
        return all(p.status == "refreshed" for p in self.pivots)

    def __str__(self) -> str:
        lines = [f"{self.path} -> {self.out}"]
        for p in self.pivots:
            where = p.before if p.before == p.after else f"{p.before} -> {p.after}"
            lines.append(f"  {p.name} ({p.sheet}!{where}): {p.status}")
            lines.extend(f"    {note}" for note in p.notes)
        return "\n".join(lines)


def refresh(
    path: str | os.PathLike[str],
    out: str | os.PathLike[str] | None = None,
    *,
    extend_source: bool = True,
) -> RefreshReport:
    """Recalculate every xlpivot pivot in a file from its current source data.

    The cache and the cell values are written again, and the pivot is resized when the source
    grew. A pivot that xlpivot cannot model, or that would grow into cells that hold values, is
    left as it is and reported as "not refreshed", with the reason.

    The file is rewritten with openpyxl. A file with charts, slicers, macros, links to other
    workbooks, formulas or images (without Pillow) is refused with ``RefreshRefused``, because
    openpyxl would drop or change them. Nothing is changed in that case. Use
    ``refresh_on_open=True`` in ``add`` for such files, so Excel refreshes the pivot when the file
    opens.

    Parameters
    ----------
    path : str or os.PathLike
        The .xlsx file to refresh.
    out : str or os.PathLike or None, default None
        The file to write. ``None`` writes ``path`` itself. The folder must exist.
    extend_source : bool, default True
        Let a worksheet source grow down to the last row of the block of data that starts at its
        header. A table source always follows the table. ``False`` keeps the source range.

    Returns
    -------
    RefreshReport
        ``path``, ``out`` and one ``PivotRefresh`` per pivot (``name``, ``sheet``, ``before``,
        ``after``, ``status`` and ``notes``). ``ok`` is True when every pivot was refreshed.

    Raises
    ------
    RefreshRefused
        The file holds something the rewrite would damage.
    PivotFileError
        The file cannot be read as an .xlsx workbook.
    PivotValidationError
        ``out`` is a folder or its folder does not exist.

    Examples
    --------
    >>> report = xlpivot.refresh("report.xlsx")  # doctest: +SKIP
    >>> print(report)  # doctest: +SKIP
    report.xlsx -> report.xlsx
      RevenueByRegion (Summary!A3:D8): refreshed
    """
    src = os.fspath(path)
    dest = os.fspath(out) if out is not None else src
    if out is not None:
        if os.path.isdir(dest):
            raise PivotValidationError(f"The output path {dest} is a folder. Give a file name.")
        folder = os.path.dirname(os.path.abspath(dest))
        if not os.path.isdir(folder):
            raise PivotValidationError(f"The folder for the output file does not exist: {folder}")
    plans: list[tuple[str, str, dict[str, Any] | None, PivotRefresh]] = []
    with _Archive(src) as z:
        _refuse_unsafe(z)
        wb_rels = _targets(z, "xl/workbook.xml")
        sheets = [
            (s.get("name", ""), wb_rels[s.get(_R + "id", "")][1])
            for s in ET.fromstring(z.read("xl/workbook.xml")).iter(_M + "sheet")
        ]
        styles = _custom_formats(z)
        for sheet, part in _pivot_parts(z, sheets):
            root = ET.fromstring(z.read(part))
            loc = root.find(_M + "location")
            ref = loc.get("ref", "") if loc is not None else ""
            item = PivotRefresh(root.get("name", part), sheet, ref, ref, "not refreshed")
            try:
                plans.append((sheet, part, _plan(z, part, root, styles), item))
            except (_NotChecked, PivotError) as why:
                item.notes.append(_sentence(str(why)))
                plans.append((sheet, part, None, item))
    if not plans:
        if dest != src:
            shutil.copyfile(src, dest)  # no pivot tables: the output is a copy, unchanged
        return RefreshReport(src, dest, [])

    wb = openpyxl.load_workbook(src)
    changed = False
    for sheet, _, plan, item in plans:
        if plan is None:
            continue
        try:
            item.after = _rebuild(wb, sheet, item, plan, extend_source)
            item.status = "refreshed"
            changed = True
        except PivotError as why:
            item.notes.append(_sentence(str(why)))
    if changed:
        _save_keeping_images(wb, src, dest)
    elif dest != src:
        shutil.copyfile(src, dest)
    return RefreshReport(src, dest, [item for *_, item in plans])


def _save_keeping_images(wb: Any, src: str, dest: str) -> None:
    """Write through a temporary file, and keep the destination as it was if images were lost."""
    fd, tmp = tempfile.mkstemp(suffix=".xlsx")
    os.close(fd)
    try:
        wb.save(tmp)
        if _media_count(tmp) < _media_count(src):
            raise RefreshRefused(
                "openpyxl could not keep every image in the file, so the file was not "
                "rewritten. Install Pillow with pip install 'xlpivot[images]', or refresh in "
                "Excel. If Pillow is installed, an image may be in a format openpyxl cannot "
                "read. Nothing was changed."
            )
        shutil.copyfile(tmp, dest)
    finally:
        os.unlink(tmp)


_OPEN_HINT = (
    "To keep the numbers current, add the pivot with refresh_on_open=True so Excel refreshes it "
    "when the file opens, or refresh it in Excel."
)


def _sentence(text: str) -> str:
    """A note starts with a capital letter and ends with a full stop."""
    text = text[:1].upper() + text[1:]
    return text if text.endswith((".", "!", "?")) else text + "."


def _refuse_unsafe(z: _Archive) -> None:
    names = z.namelist()
    for prefix, what in _UNSAFE:
        if any(n.startswith(prefix) for n in names):
            raise RefreshRefused(
                f"The file holds {what}, which openpyxl would drop when it rewrites the file. "
                f"{_OPEN_HINT} Nothing was changed."
            )
    if any(n.startswith("xl/media/") for n in names) and not _keeps_images():
        raise RefreshRefused(
            "The file holds images, and openpyxl keeps them only when Pillow is installed. "
            "Install Pillow (pip install 'xlpivot[images]') or refresh in Excel. "
            "Nothing was changed."
        )
    for n in names:
        if n.startswith("xl/drawings/drawing") and n.endswith(".xml") and _SHAPES.search(z.read(n)):
            raise RefreshRefused(
                "The file holds charts or shapes, which openpyxl would drop when it rewrites "
                f"the file. {_OPEN_HINT} Nothing was changed."
            )
        if n.startswith("xl/worksheets/sheet") and n.endswith(".xml"):
            if re.search(rb"<f[ >/]", z.read(n)):
                raise RefreshRefused(
                    "The file holds formulas. openpyxl drops their saved results when it "
                    "rewrites the file, so nothing was changed."
                )


def _keeps_images() -> bool:
    """True when openpyxl can read the images it will have to write again."""
    return getattr(_openpyxl_drawings, "PILImage", None) is not None


def _media_count(path: str) -> int:
    with zipfile.ZipFile(path) as z:
        return sum(1 for n in z.namelist() if n.startswith("xl/media/"))


def _custom_formats(z: _Archive) -> dict[int, str]:
    if "xl/styles.xml" not in z.namelist():
        return {}
    root = ET.fromstring(z.read("xl/styles.xml"))
    return {int(n.get("numFmtId", "0")): n.get("formatCode", "") for n in root.iter(_M + "numFmt")}


def _plan(z: _Archive, part: str, root: ET.Element, styles: dict[int, str]) -> dict[str, Any]:
    cache_parts = [t for _, (k, t) in _targets(z, part).items() if k.endswith("CacheDefinition")]
    if not cache_parts:
        raise _NotChecked("the pivot has no cache definition")
    cache = ET.fromstring(z.read(cache_parts[0]))
    kind = cache.find(_M + "cacheSource")
    ws_src = cache.find(f"{_M}cacheSource/{_M}worksheetSource")
    if kind is None or kind.get("type") != "worksheet" or ws_src is None:
        raise _NotChecked("the source is not a worksheet range or table")
    if ws_src.get(_R + "id"):
        raise _NotChecked("the source is in another file")
    for tag in ("formats", "conditionalFormats", "chartFormats"):
        node = root.find(_M + tag)
        if node is not None and len(node):
            raise _NotChecked(
                f"the pivot has formatting set in Excel ({tag}), which refresh would remove"
            )
    spec = _read_spec(root, cache)
    plain = dataclasses.replace(spec, captions=())
    if any(spec.data_caption(f, how) != plain.data_caption(f, how) for f, how in spec.values):
        raise _NotChecked("the value fields have custom captions")
    formats: list[str | None] = []
    fields_node = root.find(_M + "dataFields")
    for d in fields_node if fields_node is not None else []:
        ident = int(d.get("numFmtId", "0"))
        formats.append(None if ident == 0 else styles.get(ident, BUILTIN_FORMATS.get(ident)))
    style = root.find(_M + "pivotTableStyleInfo")
    return {
        "spec": spec,
        "formats": formats,
        "style": style.get("name") if style is not None else None,
        "on_open": cache.get("refreshOnLoad") == "1",
        "autofit": root.get("useAutoFormatting") == "1",
        "table": ws_src.get("name"),
        "sheet": ws_src.get("sheet"),
        "ref": ws_src.get("ref"),
    }


def _block_end(sheet: Any, c0: int, c1: int, header: int, old_end: int) -> int:
    """The last row of the block of data under the header, which may be above or below old_end.

    If rows below a gap inside the old range still hold data, the old end is kept, so the source
    reader reports the empty row instead of the data after it being dropped without a word.
    """
    rows = rows_with_data(sheet, c0, c1, header)
    end = header
    while end + 1 in rows:
        end += 1
    if end < old_end and any(end + 2 <= r <= old_end for r in rows):
        return old_end
    return end


def _box(spec: PivotSpec, laid: Any, row0: int, col0: int) -> tuple[int, int, int, int]:
    top = row0 - (len(laid.page) + 1 if laid.page else 0)
    return top, col0, row0 + laid.height - 1, col0 + laid.width - 1


def _rebuild(
    wb: Any, sheet: str, item: PivotRefresh, plan: dict[str, Any], extend_source: bool
) -> str:
    ws = wb[sheet]
    spec: PivotSpec = plan["spec"]
    old = next((p for p in ws._pivots if p.name == item.name), None)
    if old is None:
        raise PivotValidationError("the pivot was not found when the file was loaded")
    try:
        c0, r0, c1, r1 = range_boundaries(item.before)
    except (ValueError, TypeError):
        raise PivotValidationError("the pivot has no valid location") from None
    if None in (c0, r0, c1, r1) or not (1 <= r0 <= r1 <= MAX_ROW and 1 <= c0 <= c1 <= MAX_COLUMN):
        raise PivotValidationError("the pivot's location is outside the sheet")
    n_pages = len(spec.filters)
    o_top = r0 - (n_pages + 1 if n_pages else 0)

    if plan["table"]:
        source: Any = plan["table"]
    else:
        if plan["sheet"] not in wb.sheetnames:
            raise PivotValidationError(f"the source sheet {plan['sheet']!r} is missing")
        data = wb[plan["sheet"]]
        try:
            s0, t0, s1, t1 = range_boundaries(plan["ref"])
        except (ValueError, TypeError):
            raise PivotValidationError("the pivot's source range is not valid") from None
        if None in (s0, t0, s1, t1) or not (
            1 <= t0 <= t1 <= MAX_ROW and 1 <= s0 <= s1 <= MAX_COLUMN
        ):
            raise PivotValidationError("the pivot's source range is outside the sheet")
        if extend_source:
            t1 = _block_end(data, s0, s1, t0, t1)
        source = (data, f"{get_column_letter(s0)}{t0}:{get_column_letter(s1)}{t1}")

    # The area the pivot will cover, found before anything is touched.
    snapshot = read_source(source, wb)
    if spec.group is not None:
        apply_group(snapshot, spec.group[0], spec.group[1])
    selected, hidden, notes = reconcile(spec, snapshot)
    item.notes.extend(notes)
    spec = dataclasses.replace(spec, selected=selected, hidden=hidden)
    laid = compute(spec, snapshot, r0)
    n_top, n_left, n_bottom, n_right = _box(spec, laid, r0, c0)
    saved: dict[tuple[int, int], tuple[Any, str, str]] = {}
    for (r, c), held in ws._cells.items():
        in_old = o_top <= r <= r1 and c0 <= c <= c1
        if in_old:
            saved[(r, c)] = (held.value, held.data_type, held.number_format)
        elif held.value is not None and n_top <= r <= n_bottom and n_left <= c <= n_right:
            raise PivotValidationError(
                f"The pivot would grow into cell {get_column_letter(c)}{r}, which holds a "
                "value. Move what is there, or move the pivot, and run refresh again."
            )
    for r, c in saved:
        ws._cells[(r, c)].value = None
        ws._cells[(r, c)].number_format = "General"
    ws._pivots.remove(old)
    values = [(f, how, fmt) for (f, how), fmt in zip(spec.values, plan["formats"], strict=True)]
    level_names = (
        {level_name(lv, spec.group[0]) for lv in spec.group[1]} if spec.group is not None else set()
    )

    def fold(axis: Sequence[str]) -> list[str]:
        """The axis as the caller wrote it: a run of date levels becomes the date field."""
        out: list[str] = []
        for f in axis:
            name = spec.group[0] if f in level_names and spec.group else f
            if name not in out:
                out.append(name)
        return out

    try:
        info = add(
            source,
            target=ws.cell(r0, c0),
            name=spec.name,
            rows=fold(spec.rows),
            columns=fold(spec.columns),
            group_dates={spec.group[0]: list(spec.group[1])} if spec.group else None,
            values=values,
            show_values_as={
                (f, how): s for (f, how), s in zip(spec.values, spec.shows, strict=True) if s
            }
            or None,
            filters=list(spec.filters),
            filter_values=dict(spec.selected) or None,
            hide_items=dict(spec.hidden) or None,
            grand_total_row=spec.grand_total_row,
            grand_total_column=spec.grand_total_column,
            subtotals={f: False for f in spec.no_subtotals} or True,
            values_on_rows=spec.values_on_rows,
            layout=spec.layout,
            classic=spec.classic,
            repeat_item_labels=spec.repeat_labels,
            subtotal_position=spec.subtotal_position,
            row_header_caption=None if spec.row_header == "Row Labels" else spec.row_header,
            column_header_caption=(
                None if spec.column_header == "Column Labels" else spec.column_header
            ),
            sort={f: o for f, o, by in spec.sorts if not by} or None,
            sort_by_value={f: o for f, o, by in spec.sorts if by} or None,
            refresh_on_open=plan["on_open"],
            autofit=plan["autofit"],
            **({"style": plan["style"]} if plan["style"] else {}),
        )
    except PivotError:
        for (r, c), (value, kind, fmt) in saved.items():
            cell = ws._cells[(r, c)]
            cell.value = value
            cell.data_type = kind  # text that starts with "=" must stay text
            cell.number_format = fmt
        ws._pivots.append(old)
        raise
    return info.location
