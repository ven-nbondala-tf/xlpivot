"""Recalculate the pivots of an existing file from their current source, without Excel."""

from __future__ import annotations

import dataclasses
import datetime as dt
import math
import os
import re
import shutil
import tempfile
import zipfile
from collections.abc import Sequence
from dataclasses import dataclass, field
from typing import Any
from xml.etree import ElementTree as ET

from openpyxl.styles.numbers import BUILTIN_FORMATS
from openpyxl.utils import get_column_letter, range_boundaries

from xlpivot.api import MAX_COLUMN, MAX_ROW, add
from xlpivot.check import (
    _M,
    _R,
    _Archive,
    _load,
    _NotChecked,
    _pivot_parts,
    _read_spec,
    _targets,
)
from xlpivot.compute import compute
from xlpivot.dashboard import update_tiles
from xlpivot.errors import PivotError, PivotValidationError, RefreshRefused
from xlpivot.grouping import apply_group, level_name
from xlpivot.model import PivotSpec
from xlpivot.patch import (
    carry_cache_extension,
    carry_chart_formats,
    carry_ids,
    cell_xml,
    extension_id,
    format_codes,
    package_map,
    patch_sheet,
    renumber_formats,
    shared_items,
    slicer_fields,
    style_map,
    timeline_cache_ids,
    write_package,
)
from xlpivot.selection import _same, distinct, reconcile
from xlpivot.slicers import carry_slicer_selection
from xlpivot.source import read_source, rows_with_data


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

    Only the parts that hold a pivot are changed: the pivot table, its cache and the cells of the
    pivot. Every other part of the file is copied byte for byte, so charts, images, shapes,
    formulas, conditional formatting, tables and slicers are kept exactly. Formulas outside the
    pivot keep their saved results until Excel recalculates them. A macro-enabled file
    (``vbaProject.bin``) is refused with ``RefreshRefused`` and nothing is changed. A slicer keeps
    its selection when items are added or removed: an item that stays keeps its selection, and a
    new item is selected when every item was selected and left out otherwise, as Excel does. The
    slicer cache and the hidden items of every connected pivot are rewritten to match. A pivot
    that shares its cache with one that cannot be refreshed, or a timeline whose items changed,
    is reported as not refreshed.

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
        The file holds macros, or needs a cell style that it does not have.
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
        sheets = _sheet_parts(z)
        styles = _custom_formats(z)
        pivot_parts = _pivot_parts(z, sheets)
        old_map = package_map(z, sheets, pivot_parts)
        for sheet, part in pivot_parts:
            root = ET.fromstring(z.read(part))
            loc = root.find(_M + "location")
            ref = loc.get("ref", "") if loc is not None else ""
            item = PivotRefresh(root.get("name", part), sheet, ref, ref, "not refreshed")
            try:
                if (sheet, item.name) not in old_map:
                    raise _NotChecked("the pivot cache holds no records")
                plans.append((sheet, part, _plan(z, part, root, styles), item))
            except (_NotChecked, PivotError) as why:
                item.notes.append(_sentence(str(why)))
                plans.append((sheet, part, None, item))
        formulas = _has_formulas(z)
        style_xml = z.read("xl/styles.xml") if "xl/styles.xml" in z.namelist() else None
        old_caches = {o.cache: z.read(o.cache) for o in old_map.values()}
        slicers = slicer_fields(z)
        timelines = timeline_cache_ids(z)
    if not plans:
        if dest != src:
            shutil.copyfile(src, dest)  # no pivot tables: the output is a copy, unchanged
        return RefreshReport(src, dest, [])

    wb = _load(src, data_only=formulas)
    wb_formulas = _load(src) if formulas else None
    for sheet, _, plan, item in plans:
        if plan is None:
            continue
        try:
            cache_id = extension_id(old_caches[old_map[(sheet, item.name)].cache])
            item.after = _rebuild(
                wb,
                sheet,
                item,
                plan,
                extend_source,
                wb_formulas,
                slicers.get(cache_id or "", set()),
            )
            item.status = "refreshed"
        except PivotError as why:
            item.notes.append(_sentence(str(why)))
    # A failed pivot leaves its cache shared with the ones that succeeded, so it must not hold
    # the others back: its own parts are simply not replaced.
    done = [(s_, p_, pl, it) for s_, p_, pl, it in plans if it.status == "refreshed" and pl]
    if not done:
        if dest != src:
            shutil.copyfile(src, dest)
        return RefreshReport(src, dest, [item for *_, item in plans])
    _write(src, dest, wb, done, plans, old_map, old_caches, slicers, timelines, style_xml)
    return RefreshReport(src, dest, [item for *_, item in plans])


def _sheet_parts(z: Any) -> list[tuple[str, str]]:
    wb_rels = _targets(z, "xl/workbook.xml")
    return [
        (s.get("name", ""), wb_rels[s.get(_R + "id", "")][1])
        for s in ET.fromstring(z.read("xl/workbook.xml")).iter(_M + "sheet")
    ]


def _has_formulas(z: Any) -> bool:
    return any(
        n.startswith("xl/worksheets/sheet")
        and n.endswith(".xml")
        and re.search(rb"<f[ >/]", z.read(n))
        for n in z.namelist()
    )


def _write(
    src: str,
    dest: str,
    wb: Any,
    done: Sequence[tuple[str, str, dict[str, Any] | None, PivotRefresh]],
    plans: Sequence[tuple[str, str, dict[str, Any] | None, PivotRefresh]],
    old_map: dict[tuple[str, str], Any],
    old_caches: dict[str, bytes],
    slicers: dict[str, set[str]],
    timelines: set[str],
    style_xml: bytes | None,
) -> None:
    """Build the new parts in a temporary file, then copy the original with only those replaced."""
    fd, tmp = tempfile.mkstemp(suffix=".xlsx")
    os.close(fd)
    out = tempfile.mkstemp(suffix=".xlsx")
    os.close(out[0])
    try:
        wb.save(tmp)
        with zipfile.ZipFile(tmp) as zt:
            tsheets = _sheet_parts(zt)
            tparts = _pivot_parts(zt, tsheets)  # type: ignore[arg-type]
            new_map = package_map(zt, tsheets, tparts)
            replaced: dict[str, bytes] = {}
            old_codes = format_codes(style_xml)
            new_codes = format_codes(
                zt.read("xl/styles.xml") if "xl/styles.xml" in zt.namelist() else None
            )
            # The formats of a chart drawn from a pivot name fields and items by position.
            tables: dict[tuple[str, str], bytes] = {}
            caches: dict[tuple[str, str], bytes] = {}
            for sheet, _, plan, item in done:
                old, new = old_map[(sheet, item.name)], new_map[(sheet, item.name)]
                table = renumber_formats(zt.read(new.table), new_codes, old_codes)
                cache = carry_cache_extension(
                    old_caches[old.cache],
                    renumber_formats(zt.read(new.cache), new_codes, old_codes),
                )
                assert plan is not None
                carried = carry_chart_formats(
                    plan["table_xml"], table, old_caches[old.cache], cache
                )
                if carried is None:
                    item.status = "not refreshed"
                    item.after = item.before
                    item.notes.append(
                        "A chart is drawn from this pivot, and the fields or items it formats "
                        "changed, so the chart formats would no longer match. Refresh in Excel."
                    )
                else:
                    tables[(sheet, item.name)], caches[(sheet, item.name)] = carried, cache
            done = [d for d in done if d[3].status == "refreshed"]
            # Slicers and timelines point into the shared items of a cache by position, and so
            # do the definitions of pivots that are left as they are and share the cache.
            left_behind = {
                old_map[(sh, it.name)].cache
                for sh, _, _, it in plans
                if it.status != "refreshed" and (sh, it.name) in old_map
            }
            blocked: dict[str, str] = {}
            for sheet, _, _, item in done:
                old, new = old_map[(sheet, item.name)], new_map[(sheet, item.name)]
                if old.cache in blocked:
                    continue
                new_xml = caches[(sheet, item.name)]
                if old.cache in left_behind and not _same_items(
                    old_caches[old.cache], new_xml, None
                ):
                    blocked[old.cache] = (
                        "Another pivot on the same source cannot be refreshed and shares the "
                        "cache, and the items changed, so it would no longer match. "
                        "Refresh in Excel."
                    )
                elif (
                    (slicer_id := extension_id(old_caches[old.cache])) in timelines
                    and slicer_id in slicers
                    and not _same_items(old_caches[old.cache], new_xml, slicers[slicer_id or ""])
                ):
                    blocked[old.cache] = (
                        "A timeline uses a field of this pivot whose items changed, so the "
                        "timeline would no longer match. Refresh in Excel."
                    )
            for sheet, _, _, item in done:
                old = old_map[(sheet, item.name)]
                if old.cache in blocked:
                    item.status = "not refreshed"
                    item.after = item.before
                    item.notes.append(blocked[old.cache])
            live = [d for d in done if d[3].status == "refreshed"]
            if not live:
                if dest != src:
                    shutil.copyfile(src, dest)
                return
            styles = style_map(style_xml)
            boxes: dict[str, list[tuple[int, int, int, int]]] = {}
            cells: dict[str, dict[tuple[int, int], str]] = {}
            for sheet, _, plan, item in live:
                old, new = old_map[(sheet, item.name)], new_map[(sheet, item.name)]
                table, cache = carry_ids(
                    tables[(sheet, item.name)], caches[(sheet, item.name)], old
                )
                replaced[old.table] = table
                replaced[old.cache] = cache
                replaced[old.records] = zt.read(new.records)
                assert plan is not None
                if plan.get("unchanged"):
                    continue
                boxes.setdefault(old.sheet_part, []).append(plan["old_box"])
                for area in (plan["old_box"], plan["new_box"]):
                    cells.setdefault(old.sheet_part, {}).update(cell_xml(wb[sheet], area, styles))
        with zipfile.ZipFile(src) as zo:
            slicer_parts = {
                n: zo.read(n)
                for n in zo.namelist()
                if n.startswith("xl/slicerCaches/") and n.endswith(".xml")
            }
            if slicer_parts:
                replaced.update(
                    carry_slicer_selection(
                        slicer_parts,
                        {
                            old_map[(s_, i_.name)].cache: old_caches[old_map[(s_, i_.name)].cache]
                            for s_, _, _, i_ in live
                        },
                        {
                            old_map[(s_, i_.name)].cache: replaced[old_map[(s_, i_.name)].cache]
                            for s_, _, _, i_ in live
                        },
                        {
                            old_map[(s_, i_.name)].table: replaced[old_map[(s_, i_.name)].table]
                            for s_, _, _, i_ in live
                        },
                        {i_.name: old_map[(s_, i_.name)].table for s_, _, _, i_ in live},
                    )
                )
            for part, box_list in boxes.items():
                replaced[part] = patch_sheet(zo.read(part), box_list, cells[part])
            refreshed = [(sheet, item.after, wb[sheet]) for sheet, _, _, item in live]
            for _title, part in _sheet_parts(zo):
                xml = replaced.get(part) or zo.read(part)
                if b"GETPIVOTDATA" in xml:
                    updated = update_tiles(xml, refreshed)
                    if updated != xml:
                        replaced[part] = updated
        write_package(src, out[1], replaced)
        shutil.copyfile(out[1], dest)
    finally:
        os.unlink(tmp)
        os.unlink(out[1])


def _same_items(old_xml: bytes, new_xml: bytes, fields: set[str] | None) -> bool:
    """True when the listed fields (all fields with items, for None) have the same items."""
    before, after = shared_items(old_xml), shared_items(new_xml)
    return all(before.get(f) == after.get(f) for f in (before if fields is None else fields))


_OPEN_HINT = (
    "To keep the numbers current, add the pivot with refresh_on_open=True so Excel refreshes it "
    "when the file opens, or refresh it in Excel."
)


def _sentence(text: str) -> str:
    """A note starts with a capital letter and ends with a full stop."""
    text = text[:1].upper() + text[1:]
    return text if text.endswith((".", "!", "?")) else text + "."


def _refuse_unsafe(z: _Archive) -> None:
    if any(n == "xl/vbaProject.bin" for n in z.namelist()):
        raise RefreshRefused(
            "The file holds macros (a macro-enabled workbook). refresh does not handle those. "
            f"{_OPEN_HINT} Nothing was changed."
        )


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
    for tag in ("formats", "conditionalFormats"):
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
        "table_xml": z.read(part),
        "cache_root": cache,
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


def _same_cell(new: tuple[Any, str, str], old: tuple[Any, str, str]) -> bool:
    """Whether a rebuilt pivot cell holds what the file has: same value, same format.

    Numbers are equal when they differ only by floating point rounding, and a number stored as
    an integer or a float, or as a date, counts as the same.
    """
    (nv, nk, nf), (ov, ok, of) = new, old
    if nf != of:
        return False
    if isinstance(nv, bool) or isinstance(ov, bool):
        return bool(nv == ov)
    if isinstance(nv, int | float) and isinstance(ov, int | float):
        return math.isclose(nv, ov, rel_tol=1e-12, abs_tol=1e-12)
    return bool(nv == ov and (nk == ok or {nk, ok} <= {"n", "d"}))


def _keep_new_items_out(
    hidden: Any, snapshot: Any, cache_root: ET.Element | None, slicer_names: set[str]
) -> Any:
    """Hide the items that are new in a field a slicer uses, when the selection is partial.

    Excel leaves a new item out of a slicer that had only some items selected, and selects it
    when every item was selected. A field with nothing hidden is a full selection.
    """
    if cache_root is None:
        return hidden
    out = dict(hidden)
    for name in sorted(slicer_names):
        if name not in out or name not in snapshot.headers:
            continue
        field = next((f for f in cache_root.iter(_M + "cacheField") if f.get("name") == name), None)
        shared = field.find(_M + "sharedItems") if field is not None else None
        if shared is None or not len(shared):
            continue
        old = [_typed_item(node) for node in shared]
        seen = distinct(snapshot.columns[snapshot.index(name)])
        new = [v for v in seen if not any(_same(v, o) for o in old)]
        if new:
            out[name] = (*out[name], *new)
    return tuple(out.items())


def _typed_item(node: ET.Element) -> Any:
    tag, raw = node.tag.removeprefix(_M), node.get("v")
    if raw is None:
        return None
    if tag == "n":
        return float(raw)
    if tag == "b":
        return raw == "1"
    if tag == "d":
        return dt.datetime.fromisoformat(raw)
    return raw


def _box(spec: PivotSpec, laid: Any, row0: int, col0: int) -> tuple[int, int, int, int]:
    top = row0 - (len(laid.page) + 1 if laid.page else 0)
    return top, col0, row0 + laid.height - 1, col0 + laid.width - 1


def _formula_without_result(wb_f: Any, wb: Any, source: Any, table: str | None) -> bool:
    """True when the source range holds a formula whose result the file did not save."""
    if table:
        for ws in wb_f.worksheets:
            if table in ws.tables:
                name, ref = ws.title, ws.tables[table].ref
                break
        else:
            return False
    else:
        name, ref = source[0].title, source[1]
    c0, r0, c1, r1 = range_boundaries(ref)
    formulas, values = wb_f[name], wb[name]
    for row in formulas.iter_rows(min_row=r0, max_row=r1, min_col=c0, max_col=c1):
        for cell in row:
            if cell.data_type == "f" and values[cell.coordinate].value is None:
                return True
    return False


def _holds_formula(wb_formulas: Any, sheet: str, row: int, col: int) -> bool:
    """True when the cell is a formula, even one whose result the file did not save."""
    if wb_formulas is None:
        return False
    held = wb_formulas[sheet]._cells.get((row, col))
    return held is not None and held.data_type == "f"


def _rebuild(
    wb: Any,
    sheet: str,
    item: PivotRefresh,
    plan: dict[str, Any],
    extend_source: bool,
    wb_formulas: Any = None,
    slicer_names: set[str] = frozenset(),  # type: ignore[assignment]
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

    if wb_formulas is not None and _formula_without_result(wb_formulas, wb, source, plan["table"]):
        raise PivotValidationError(
            "the source holds a formula whose result the file did not save, so its value is "
            "not known. Open the file in Excel and save it, then refresh again"
        )
    # The area the pivot will cover, found before anything is touched.
    snapshot = read_source(source, wb)
    if spec.group is not None:
        apply_group(snapshot, spec.group[0], spec.group[1])
    selected, hidden, notes = reconcile(spec, snapshot)
    hidden = _keep_new_items_out(hidden, snapshot, plan.get("cache_root"), slicer_names)
    item.notes.extend(notes)
    spec = dataclasses.replace(spec, selected=selected, hidden=hidden)
    laid = compute(spec, snapshot, r0)
    n_top, n_left, n_bottom, n_right = _box(spec, laid, r0, c0)
    plan["old_box"] = (o_top, c0, r1, c1)
    plan["new_box"] = (n_top, n_left, n_bottom, n_right)
    saved: dict[tuple[int, int], tuple[Any, str, str]] = {}
    for (r, c), held in ws._cells.items():
        in_old = o_top <= r <= r1 and c0 <= c <= c1
        if in_old:
            saved[(r, c)] = (held.value, held.data_type, held.number_format)
        elif (
            (held.value is not None or _holds_formula(wb_formulas, sheet, r, c))
            and n_top <= r <= n_bottom
            and n_left <= c <= n_right
        ):
            raise PivotValidationError(
                f"The pivot would grow into cell {get_column_letter(c)}{r}, which holds a "
                "value or a formula. Move what is there, or move the pivot, and run refresh "
                "again."
            )
    if wb_formulas is not None:
        for (r, c), held in wb_formulas[sheet]._cells.items():
            if (
                held.data_type == "f"
                and (r, c) not in ws._cells
                and n_top <= r <= n_bottom
                and n_left <= c <= n_right
                and not (o_top <= r <= r1 and c0 <= c <= c1)
            ):
                raise PivotValidationError(
                    f"The pivot would grow into cell {get_column_letter(c)}{r}, which holds a "
                    "formula. Move what is there, or move the pivot, and run refresh again."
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
        """The axis as the caller wrote it: every level of the group becomes the date field."""
        whole = spec.group is not None and level_names <= set(axis)
        out: list[str] = []
        for f in axis:
            # a pivot that shows only some levels of the cache keeps the level names
            name = spec.group[0] if whole and f in level_names and spec.group else f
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
            group_unused=True,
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
        # a field a slicer uses keeps its shared items, or the slicer would not match the cache
        rebuilt = next(p for p in ws._pivots if p.name == item.name)
        for name in sorted(slicer_names):
            if name in [str(h) for h in rebuilt.cache.source.headers]:
                rebuilt.cache.axis_fields.setdefault(name, None)
    except PivotError:
        for (r, c), (value, kind, fmt) in saved.items():
            cell = ws._cells[(r, c)]
            cell.value = value
            cell.data_type = kind  # text that starts with "=" must stay text
            cell.number_format = fmt
        ws._pivots.append(old)
        raise
    # a pivot whose cells came out the same keeps its sheet part as it was
    plan["unchanged"] = plan["old_box"] == plan["new_box"] and all(
        (r, c) in saved
        and _same_cell((cell.value, cell.data_type, cell.number_format), saved[(r, c)])
        for (r, c), cell in ws._cells.items()
        if plan["old_box"][0] <= r <= plan["old_box"][2]
        and plan["old_box"][1] <= c <= plan["old_box"][3]
        and (cell.value is not None or (r, c) in saved)
    )
    return info.location
