"""Random pivots, an independent calculation of their numbers, and a table of bad arguments.

Ported from the audit scripts. ``fuzz`` builds random pivots and, for each one that builds,
checks that ``check`` says current, that ``refresh`` of the unchanged file changes no cell, and
that an openpyxl load and save leaves it current. ``oracle`` recomputes every leaf group and every
number a subtotal or grand total could hold from the source rows alone.
"""

from __future__ import annotations

import bisect
import datetime
import datetime as dt
import itertools
import json
import os
import random
import re
import traceback
import warnings
import zipfile
from decimal import Decimal
from pathlib import Path
from typing import Any

import openpyxl

import xlpivot
from xlpivot import PivotError

HEADERS = ["Region", "Quarter", "Flag", "Day", "Revenue", "Units", "Code", "Team", "Site", "Tier"]
AGGS = ["sum", "count", "average", "min", "max"]


def sales(path: Path) -> None:
    """A small sales workbook with a Data sheet and an empty Summary sheet."""
    rev = {
        ("East", "Q1", "Online"): 100, ("East", "Q1", "Store"): 150,
        ("East", "Q2", "Online"): 200, ("East", "Q2", "Store"): 120,
        ("West", "Q1", "Online"): 300, ("West", "Q1", "Store"): 80,
        ("West", "Q2", "Online"): 250, ("West", "Q2", "Store"): 170,
        ("North", "Q1", "Online"): 90, ("North", "Q1", "Store"): 60,
        ("North", "Q2", "Online"): 140, ("North", "Q2", "Store"): 110,
    }  # fmt: skip
    wb = openpyxl.Workbook()
    data = wb.active
    data.title = "Data"
    data.append(["Region", "Quarter", "Channel", "Product", "Revenue", "Units"])
    for (region, quarter, channel), value in rev.items():
        data.append([region, quarter, channel, "Widget", value, value // 10])
    wb.create_sheet("Summary")
    wb.save(path)


def _source(rng: random.Random) -> tuple[list[str], list[list[Any]]]:
    regions = rng.choice(
        [["East", "West", "North"], ["East", "east", "West"], ["A"], list("xyzwv")]
    )
    day0 = dt.datetime(2026, 1, 1)
    span = rng.choice([4, 4, 900])  # a few days, or a few years for grouping
    rows = []
    for _ in range(rng.randint(1, 40)):
        rows.append(
            [
                rng.choice(regions + [None] * rng.choice([0, 0, 1])),
                rng.choice(["Q1", "Q2", "Q3"]),
                rng.choice([True, False] + [None] * rng.choice([0, 1])),
                day0 + dt.timedelta(days=rng.randint(0, span)),
                rng.choice(
                    [
                        rng.randint(-50, 500),
                        round(rng.uniform(-10, 999), 2),
                        Decimal(str(round(rng.uniform(0, 99), 2))),
                        None,
                    ]
                ),
                rng.randint(0, 20),
                rng.choice([101, 205, "A7", "B2"]),
                rng.choice(["red", "Blue", "green"]),
                rng.choice(["n", "s", None]),
                rng.choice(["t1", "t2"]),
            ]
        )
    return HEADERS, rows


def _options(
    rng: random.Random, k: int, formats: bool, data: list[list[Any]] | None = None
) -> dict[str, Any]:
    axis = ["Region", "Quarter", "Flag", "Code", "Team", "Site", "Tier"] + (
        ["Day"] if rng.random() < 0.3 else []
    )
    rng.shuffle(axis)
    nr = rng.choice([1, 2, 3, 3, 4, 5, 6])  # up to the limit; grouped dates add levels
    nc, nf = rng.randint(0, 2), rng.choice([0, 1, 2, 3, 4])
    rows, cols, filt = axis[:nr], axis[nr : nr + nc], axis[nr + nc : nr + nc + nf]
    vals: list[tuple[str, ...]] = []
    for _ in range(rng.choice([1, 2, 3, 4, 6, 10])):
        field, agg = rng.choice(["Revenue", "Units"]), rng.choice(AGGS)
        if any(v[0] == field and v[1] == agg for v in vals):
            continue
        fmt = rng.choice([None, None, "currency", "number", "number2", "percent", '#,##0.0 "u"'])
        vals.append((field, agg, fmt) if fmt and formats else (field, agg))
    kw: dict[str, Any] = dict(rows=rows, columns=cols, filters=filt, values=vals, name=f"P{k}")
    if data and rng.random() < 0.4:
        col = {h: i for i, h in enumerate(HEADERS)}
        seen = {f: sorted({str(r[col[f]]) for r in data if r[col[f]] is not None}) for f in axis}
        chosen = {
            f: rng.sample(seen[f], rng.randint(1, min(2, len(seen[f]))))
            for f in filt
            if f not in ("Day", "Flag") and seen[f]
        }
        hidden = {
            f: rng.sample(seen[f], 1)
            for f in rows + cols
            if f not in ("Day", "Flag") and len(seen[f]) > 1 and rng.random() < 0.5
        }
        if chosen and rng.random() < 0.7:
            kw_sel: dict[str, Any] = {"filter_values": chosen}
            if hidden:
                kw_sel["hide_items"] = hidden
        elif hidden:
            kw_sel = {"hide_items": hidden}
        else:
            kw_sel = {}
    else:
        kw_sel = {}
    kw.update(kw_sel)
    if rng.random() < 0.2:
        pick = rng.choice(vals)
        kw["show_values_as"] = {
            (pick[0], pick[1]): rng.choice(
                ["percent_of_total", "percent_of_column", "percent_of_row"]
            )
        }
    if rng.random() < 0.5:
        kw["layout"] = rng.choice(["compact", "outline", "tabular"])
    if rng.random() < 0.15:
        kw["classic"] = True
        kw.pop("layout", None)
    if rng.random() < 0.25 and kw.get("layout") in ("outline", "tabular"):
        kw["repeat_item_labels"] = True
    if rng.random() < 0.3:
        kw["subtotals"] = rng.choice(
            [False, True, {f: rng.choice([True, False]) for f in rows + cols}]
        )
    if rng.random() < 0.25:
        kw["subtotal_position"] = rng.choice(["top", "bottom"])
    if rng.random() < 0.25:
        kw["grand_total_row"] = False
    if rng.random() < 0.25:
        kw["grand_total_column"] = False
    if rng.random() < 0.15:
        kw["values_on_rows"] = True
    if rng.random() < 0.15:
        kw["row_header_caption"] = "Things"
    if rng.random() < 0.15:
        kw["refresh_on_open"] = True
    if formats and rng.random() < 0.2:
        kw["currency_symbol"] = rng.choice(["€", "₹", "USD "])
    if (
        ("Day" in rows or "Day" in cols)
        and kw.get("layout", "compact") == "compact"
        and not kw.get("classic")
        and rng.random() < 0.7
    ):
        kw["group_dates"] = {"Day": rng.sample(["years", "quarters", "months"], rng.randint(1, 3))}
    return kw


def fuzz(n: int, seed: int, folder: Path, *, formats: bool = True) -> dict[str, Any]:
    """Build ``n`` random pivots in ``folder``. Returns the ones that built and every problem."""
    rng = random.Random(seed)
    result: dict[str, Any] = {"ok": [], "refused": {}, "bugs": []}
    warnings.simplefilter("ignore")
    for k in range(n):
        head, data = _source(rng)
        wb = openpyxl.Workbook()
        d = wb.active
        d.title = "Data"
        d.append(head)
        for r in data:
            d.append(r)
        for r in range(2, len(data) + 2):
            d.cell(r, 4).number_format = "yyyy-mm-dd"
        s = wb.create_sheet("S", 0)
        kw = _options(rng, k, formats, data)
        target = f"{rng.choice('ABC')}{rng.randint(4, 8)}"
        path = folder / f"f{seed}_{k}.xlsx"
        try:
            info = xlpivot.add(d, target=s[target], **kw)
            if k % 3 == 0:  # parts refresh must leave alone: a chart, formatting and a formula
                _extras(wb, d, s)
            wb.save(path)
            if info.name != kw["name"] or [p.name for p in xlpivot.check(path).pivots] != [
                kw["name"]
            ]:
                result["bugs"].append(
                    {"k": k, "stage": "name", "err": f"named {info.name!r}, asked {kw['name']!r}",
                     "kw": kw}
                )  # fmt: skip
                continue
        except PivotError as e:
            key = f"{type(e).__name__}: {str(e).split('(')[0][:70]}"
            result["refused"][key] = result["refused"].get(key, 0) + 1
            continue
        except Exception as e:  # noqa: BLE001
            result["bugs"].append(
                {"k": k, "stage": "add", "err": f"{type(e).__name__}: {e}", "kw": kw}
            )
            continue
        problem = _after_build(path, kw)
        if problem:
            result["bugs"].append({"k": k, "kw": kw, **problem})
        else:
            result["ok"].append({"path": path, "kw": kw, "data": data})
    return result


def _several_book(
    head: list[str], data: list[list[Any]], subset: list[tuple[int, dict[str, Any]]]
) -> openpyxl.Workbook:
    """A workbook with one data sheet and one sheet (S<j>) for each pivot in ``subset``."""
    wb = openpyxl.Workbook()
    d = wb.active
    d.title = "Data"
    d.append(head)
    for r in data:
        d.append(r)
    for r in range(2, len(data) + 2):
        d.cell(r, 4).number_format = "yyyy-mm-dd"
    for j, kw in subset:
        xlpivot.add(d, target=wb.create_sheet(f"S{j}")["B5"], **kw)
    return wb


def fuzz_several(n: int, seed: int, folder: Path) -> dict[str, Any]:
    """Workbooks with two to four pivots on one data sheet, with mixed date grouping.

    Each pivot is also built alone in its own workbook. The cells of a pivot must be the same
    whether it shares the data sheet (and its caches) with others or not, the whole file must
    check as current, and a refresh must not change a cell. Returns the cases that built, the
    refused ones and every difference in ``bugs``.
    """
    rng = random.Random(seed)
    result: dict[str, Any] = {"ok": [], "refused": 0, "bugs": [], "grouped": 0, "caches": set()}
    warnings.simplefilter("ignore")
    for k in range(n):
        head, data = _source(rng)
        kws = []
        for j in range(rng.randint(2, 4)):
            kw = _options(rng, j, True, data)
            kw["name"] = f"P{k}x{j}"
            if j and rng.random() < 0.5 and "Day" not in (*kw["rows"], *kw["columns"]):
                kw["rows"] = ["Day", *kw["rows"][:5]]
                kw["columns"] = [c for c in kw["columns"] if c != "Day"]
                kw["filters"] = [f for f in kw["filters"] if f != "Day" and f not in kw["rows"]]
                kw["rows"] = [r for r in kw["rows"] if r not in kw["columns"]]
                kw.pop("layout", None)
                kw.pop("classic", None)
                kw.pop("show_values_as", None)
                kw.pop("hide_items", None)
                kw.pop("filter_values", None)
                kw["group_dates"] = {
                    "Day": rng.sample(["years", "quarters", "months"], rng.randint(1, 3))
                }
            kws.append(kw)

        try:
            alone = {}
            for j, kw in enumerate(kws):
                path = folder / f"a{seed}_{k}_{j}.xlsx"
                _several_book(head, data, [(j, kw)]).save(path)
                alone[j] = [
                    [c.value for c in row]
                    for row in openpyxl.load_workbook(path)[f"S{j}"].iter_rows()
                ]
            both = folder / f"m{seed}_{k}.xlsx"
            _several_book(head, data, list(enumerate(kws))).save(both)
        except PivotError:
            result["refused"] += 1
            continue
        except Exception as e:  # noqa: BLE001
            result["bugs"].append({"k": k, "stage": "add", "err": f"{type(e).__name__}: {e}"})
            continue
        problem = _check_several(both, alone, kws)
        if problem:
            result["bugs"].append({"k": k, "kws": kws, **problem})
        else:
            result["ok"].append(both)
            groups = {json.dumps(kw.get("group_dates"), sort_keys=True) for kw in kws}
            result["grouped"] += 1 if len(groups) > 1 else 0
            result["caches"].add(len(groups))
    return result


def _check_several(
    path: Path, alone: dict[int, list[list[Any]]], kws: list[dict[str, Any]]
) -> dict[str, str] | None:
    try:
        report = xlpivot.check(path)
        if not report.ok:
            return {"stage": "check", "err": str(report)[:400]}
        if [p.name for p in report.pivots] != [kw["name"] for kw in kws]:
            return {"stage": "names", "err": str([p.name for p in report.pivots])}
        wb = openpyxl.load_workbook(path)
        for j in alone:
            together = [[c.value for c in row] for row in wb[f"S{j}"].iter_rows()]
            if together != alone[j]:
                return {"stage": "shared-vs-alone", "err": f"pivot {j} differs"}
        copy = path.with_name(path.stem + "-r.xlsx")
        if not xlpivot.refresh(path, copy).ok:
            return {"stage": "refresh", "err": "not ok"}
        after = openpyxl.load_workbook(copy)
        for j in alone:
            if [[c.value for c in row] for row in after[f"S{j}"].iter_rows()] != alone[j]:
                return {"stage": "refresh-changed-cells", "err": f"pivot {j} changed"}
    except Exception as e:  # noqa: BLE001
        return {
            "stage": "post",
            "err": f"{type(e).__name__}: {e}",
            "tb": traceback.format_exc()[-600:],
        }
    return None


def _extras(wb: Any, data: Any, pivot_sheet: Any) -> None:
    from openpyxl.chart import BarChart, Reference
    from openpyxl.formatting.rule import CellIsRule
    from openpyxl.styles import PatternFill

    chart = BarChart()
    chart.add_data(Reference(data, min_col=5, min_row=1, max_row=6), titles_from_data=True)
    data.add_chart(chart, "N2")
    data["Z1"] = "=1+1"
    pivot_sheet.conditional_formatting.add(
        "AX1:AX9",
        CellIsRule(
            operator="greaterThan", formula=["1"], fill=PatternFill("solid", bgColor="FFC7CE")
        ),
    )


def _duplicate_extension(xml: bytes) -> bool:
    """True when one <extLst> holds two <ext> elements with the same uri."""
    at = 0
    while (start := xml.find(b"<extLst>", at)) >= 0:
        end = xml.find(b"</extLst>", start)
        if end < 0:
            return False
        uris = re.findall(rb'<ext\b[^>]*\buri="([^"]+)"', xml[start:end])
        if len(uris) != len(set(uris)):
            return True
        at = end
    return False


def _only_pivot_parts_changed(before: Path, after: Path) -> str | None:
    """None when refresh left every part but the pivot parts and the pivot sheet as it was."""
    with zipfile.ZipFile(before) as a, zipfile.ZipFile(after) as b:
        if a.namelist() != b.namelist():
            return "the parts of the file changed"
        names = a.namelist()
        sheet = next(
            (
                n
                for n in names
                if n.startswith("xl/worksheets/sheet")
                and b"pivotTable"
                in (
                    a.read(n.replace("worksheets/", "worksheets/_rels/") + ".rels")
                    if n.replace("worksheets/", "worksheets/_rels/") + ".rels" in names
                    else b""
                )
            ),
            None,
        )
        for n in names:
            if n.startswith(("xl/pivotTables/pivotTable", "xl/pivotCache/pivotCacheDef")):
                if _duplicate_extension(b.read(n)):
                    return f"{n} has two extensions with one URI in one list"
            if (
                n.startswith(("xl/pivotTables/pivotTable", "xl/pivotCache/pivotCache"))
                or n == sheet
            ):
                continue
            if a.read(n) != b.read(n):
                return f"{n} changed"
    return None


def _grid(path: Path) -> list[list[Any]]:
    return [[c.value for c in r] for r in openpyxl.load_workbook(path)["S"].iter_rows()]


def _after_build(path: Path, kw: dict[str, Any]) -> dict[str, str] | None:
    try:
        c = xlpivot.check(path)
        if not c.ok:
            return {"stage": "check-after-add", "err": str(c)[:400]}
        before = _grid(path)
        copy = path.with_name(path.stem + "-r.xlsx")
        r = xlpivot.refresh(path, copy)
        if not r.ok:
            return {"stage": "refresh-unchanged", "err": str(r)[:400]}
        if before != _grid(copy):
            return {"stage": "refresh-changed-cells", "err": "grid differs"}
        other = _only_pivot_parts_changed(path, copy)
        if other:
            return {"stage": "refresh-other-parts", "err": other}
        resaved = path.with_name(path.stem + "-o.xlsx")
        openpyxl.load_workbook(path).save(resaved)
        if "stale" in [p.status for p in xlpivot.check(resaved).pivots]:
            return {"stage": "openpyxl-resave", "err": str(xlpivot.check(resaved))[:1500]}
    except Exception as e:  # noqa: BLE001
        return {
            "stage": "post",
            "err": f"{type(e).__name__}: {e}",
            "tb": traceback.format_exc()[-600:],
        }
    return None


_LEVEL_TITLE = {"months": "Months", "quarters": "Quarters", "years": "Years"}


def _axes(kw: dict[str, Any]) -> list[str]:
    """Row then column fields, with a grouped date field replaced by its levels, years first."""
    grouped = kw.get("group_dates") or {}
    out: list[str] = []
    for x in kw["rows"] + kw["columns"]:
        if x in grouped:
            levels = [lv.lower() for lv in grouped[x]]
            order = [lv for lv in ("years", "quarters", "months") if lv in levels]
            out += [f"{_LEVEL_TITLE[lv]} ({x})" for lv in order]
        else:
            out.append(x)
    return out


def _axis_value(ix: dict[str, int], row: list[Any], x: str) -> tuple[Any, ...]:
    """The key of a row on one axis field, working group labels out from the date itself."""
    for title in ("Months", "Quarters", "Years"):
        if x.startswith(f"{title} (") and x.endswith(")"):
            day = row[ix[x[len(title) + 2 : -1]]]
            if title == "Months":
                return ("s", day.strftime("%b").casefold())
            if title == "Quarters":
                return ("s", f"qtr{(day.month - 1) // 3 + 1}")
            return ("s", str(day.year))
    return _key(row[ix[x]])


def _key(v: Any) -> tuple[Any, ...]:
    if v is None:
        return ("blank",)
    if isinstance(v, str):
        return ("s", v.casefold())
    return ("v", v)


def _agg(how: str, xs: list[Any]) -> float | None:
    nums = [float(x) for x in xs if x is not None and not isinstance(x, (bool, str))]
    if how == "count":
        return float(len(nums)) if nums else None
    if not nums:
        return None
    fn = {"sum": sum, "min": min, "max": max, "average": lambda z: sum(z) / len(z)}[how]
    return float(fn(nums))


def _close(a: float, b: float) -> bool:
    """Equal within the 15 digits that openpyxl keeps when it writes a number."""
    return abs(a - b) <= 1e-9 * max(1.0, abs(a), abs(b))


def _near(sorted_values: list[float], g: float) -> bool:
    """Whether a value in the sorted list equals ``g`` within the tolerance of ``_close``."""
    i = bisect.bisect_left(sorted_values, g - 1e-9 * max(1.0, abs(g)) * 2)
    while i < len(sorted_values) and sorted_values[i] <= g + 1e-9 * max(1.0, abs(g)) * 2:
        if _close(sorted_values[i], g):
            return True
        i += 1
    return False


def _ratio(pool: list[float], g: float) -> bool:
    """Whether ``g`` is one aggregate of the pool divided by another."""
    if g == 0:
        return True
    return any(_near(pool, a / g) for a in pool)


def oracle(ok: list[dict[str, Any]]) -> list[str]:
    """Pivots whose numbers differ from a calculation made from the source rows."""
    ix = {h: i for i, h in enumerate(HEADERS)}
    differ: list[str] = []
    for entry in ok:
        kw, data = entry["kw"], entry["data"]
        for field, picked in (kw.get("filter_values") or {}).items():
            want = {str(v).casefold() for v in ([picked] if isinstance(picked, str) else picked)}
            data = [r for r in data if str(r[ix[field]]).casefold() in want]
        for field, gone in (kw.get("hide_items") or {}).items():
            drop = {str(v).casefold() for v in ([gone] if isinstance(gone, str) else gone)}
            data = [r for r in data if str(r[ix[field]]).casefold() not in drop]
        axes = _axes(kw)
        keys = [{x: _axis_value(ix, r, x) for x in axes} for r in data]
        leaf: list[float] = []
        allowed: list[float] = []
        ratio_pools: list[list[float]] = []
        shown = kw.get("show_values_as", {})
        for field, how, *_ in kw["values"]:
            pct = (field, how) in shown
            aggregates: list[float] = []
            for take in range(len(axes) + 1):
                for sub in itertools.combinations(axes, take):
                    groups: dict[Any, list[Any]] = {}
                    for r, k in zip(data, keys, strict=True):
                        groups.setdefault(tuple(k[x] for x in sub), []).append(r[ix[field]])
                    for xs in groups.values():
                        v = _agg(how, xs)
                        if v is None:
                            continue
                        if pct:
                            if v:
                                aggregates.append(v)
                        else:
                            allowed.append(v)
                            if sub == tuple(axes):
                                leaf.append(v)
            if pct:
                allowed.append(0.0)
                ratio_pools.append(sorted(set(aggregates)))
        allowed.sort()
        got: list[float] = []
        for row in openpyxl.load_workbook(entry["path"])["S"].iter_rows():
            for c in row:
                if (
                    isinstance(c.value, (int, float))
                    and not isinstance(c.value, bool)
                    and c.data_type == "n"
                ):
                    got.append(float(c.value))
        pool = list(got)
        missing: list[float] = []
        for v in leaf:
            hit = next((i for i, g in enumerate(pool) if _close(g, v)), None)
            if hit is None:
                missing.append(v)
            else:
                pool.pop(hit)
        label_values = (101.0, 205.0) if "Code" in axes or "Code" in kw["filters"] else ()
        extra = {
            g
            for g in got
            if g not in label_values
            and not _near(allowed, g)
            and not any(_ratio(pool, g) for pool in ratio_pools)
        }
        if missing or extra:
            differ.append(f"{entry['path'].name}: missing {missing} unexplained {extra} {kw}")
    return differ


def fuzz_sorting(n: int, seed: int, folder: Path) -> dict[str, Any]:
    """Random sorted pivots. The order of the first row field is checked against the data."""
    rng = random.Random(seed)
    res: dict[str, Any] = {"ok": 0, "refused": {}, "bugs": []}

    def blank_key(v: Any) -> tuple[Any, ...]:
        return (
            (2, "")
            if v is None
            else ((0, v) if isinstance(v, (int, float)) else (1, str(v).casefold()))
        )

    for k in range(n):
        regs = rng.choice(
            [
                ["East", "West", "North", "South"],
                ["b", "A", "c", "a"],
                ["x", "y"],
                [3, 1, 2],
                ["Zed", "alpha", "Beta"],
            ]
        )
        data = [
            [
                rng.choice(regs + ([None] if rng.random() < 0.3 else [])),
                rng.choice(["P1", "P2", "P3"]),
                rng.choice(
                    [
                        rng.randint(0, 50),
                        Decimal(str(rng.randint(0, 9))),
                        round(rng.uniform(0, 9), 1),
                    ]
                ),
                rng.choice(["Q1", "Q2"]),
            ]
            for _ in range(rng.randint(2, 30))
        ]
        wb = openpyxl.Workbook()
        d = wb.active
        d.title = "Data"
        d.append(["Region", "Product", "Revenue", "Quarter"])
        for r in data:
            d.append(r)
        s = wb.create_sheet("S", 0)
        mode = rng.choice(["name", "value"])
        kw: dict[str, Any] = dict(name="P", values={"Revenue": rng.choice(AGGS)})

        def direction() -> str:
            return rng.choice(["ascending", "descending", "asc", "desc"])

        if mode == "value":
            kw["rows"] = ["Region"]
            kw["sort_by_value"] = {"Region": direction()}
        else:
            kw["rows"] = rng.choice([["Region"], ["Region", "Product"]])
            if rng.random() < 0.5:
                kw["columns"] = ["Quarter"]
            kw["sort"] = {
                f: direction() for f in kw["rows"] + kw.get("columns", []) if rng.random() < 0.8
            } or {"Region": direction()}
        if rng.random() < 0.4:
            kw["layout"] = rng.choice(["compact", "outline", "tabular"])
        if rng.random() < 0.2:
            kw["grand_total_row"] = False
        if rng.random() < 0.2:
            kw["subtotals"] = False
        path = folder / f"s{seed}_{k}.xlsx"
        try:
            xlpivot.add(d, target=s["A3"], **kw)
            wb.save(path)
        except PivotError as e:
            res["refused"][str(e)[:90]] = res["refused"].get(str(e)[:90], 0) + 1
            continue
        except Exception as e:  # noqa: BLE001
            res["bugs"].append(("add", f"{type(e).__name__}: {e}", repr(kw)))
            continue
        try:
            ws = openpyxl.load_workbook(path)["S"]
            canon = {str(r).casefold() if r is not None else None for r in regs}
            labels: list[Any] = []
            for v in [c.value for c in ws["A"]][3:]:
                if v == "Grand Total":
                    break
                if v == "(blank)" or (v is not None and str(v).casefold() in canon):
                    labels.append(None if v == "(blank)" else v)
            labels = list(dict.fromkeys(labels))
            groups: dict[Any, list[Any]] = {}
            for r in data:
                key = None if r[0] is None else (r[0].casefold() if isinstance(r[0], str) else r[0])
                groups.setdefault(key, []).append(r[2])
            lab = [
                None if x is None else (x.casefold() if isinstance(x, str) else x) for x in labels
            ]
            if set(lab) != set(groups):
                res["bugs"].append(("labels", f"grid {labels} vs groups {list(groups)}", repr(kw)))
                continue
            if mode == "name":
                first = kw["sort"].get("Region", "ascending")
                asc = sorted(lab, key=blank_key)
                if lab != (asc if first.startswith("asc") else asc[::-1]):
                    res["bugs"].append(("name-order", f"got {lab}", repr(kw)))
                    continue
            else:
                fn = {
                    "sum": sum,
                    "count": len,
                    "max": max,
                    "min": min,
                    "average": lambda z: sum(z) / len(z),
                }[kw["values"]["Revenue"]]
                tot = {g: float(fn([float(x) for x in xs])) for g, xs in groups.items()}
                vals = [tot[g] for g in lab]
                desc = kw["sort_by_value"]["Region"].startswith("desc")
                if not all(
                    (a >= b if desc else a <= b) for a, b in zip(vals, vals[1:], strict=False)
                ):
                    res["bugs"].append(
                        ("value-order", f"{list(zip(lab, vals, strict=True))}", repr(kw))
                    )
                    continue
            if not xlpivot.check(path).ok:
                res["bugs"].append(("check", "not current", repr(kw)))
                continue
            before = [[x.value for x in r] for r in ws.iter_rows()]
            out = path.with_name(path.stem + "-r.xlsx")
            r = xlpivot.refresh(path, out)
            if not r.ok or before != [
                [x.value for x in rr] for rr in openpyxl.load_workbook(out)["S"].iter_rows()
            ]:
                res["bugs"].append(("refresh", str(r)[:1500], repr(kw)))
                continue
            grown = path.with_name(path.stem + "-g.xlsx")
            w2 = openpyxl.load_workbook(path)
            w2["Data"].append([rng.choice([x for x in regs if x is not None]), "P1", 999, "Q1"])
            w2.save(grown)
            if not xlpivot.refresh(grown).ok or not xlpivot.check(grown).ok:
                res["bugs"].append(("refresh-grow", "not current after growing", repr(kw)))
                continue
            res["ok"] += 1
        except Exception as e:  # noqa: BLE001
            res["bugs"].append(
                ("post", f"{type(e).__name__}: {e} {traceback.format_exc()[-300:]}", repr(kw))
            )
    return res


# ---- bad arguments -------------------------------------------------------------------------

BASE_KW: dict[str, Any] = dict(rows=["Region"], values={"Revenue": "sum"}, name="P")
BAD: dict[str, list[Any]] = {
    "rows": [None, "Region", [], ["Nope"], ["Region", "Region"], [1], ["region"], [["Region"]], ["Revenue"]],
    "columns": [None, "Quarter", ["Nope"], ["Region"], [3]],
    "filters": ["Channel", ["Nope"], ["Region"], [None]],
    "values": [
        None, {}, [], {"Nope": "sum"}, {"Revenue": "median"}, {"Revenue": ("sum", "bogus")},
        {"Revenue": ("sum", 5)}, [("Revenue",)], [("Revenue", "sum", "currency", "x")],
        {"Revenue": ("sum", {"number_format": ""})}, {"Revenue": ("sum", {"bad": 1})},
        {"Revenue": 3}, "Revenue", {"Region": "sum"},
        {"Revenue": ("sum", {"number_format": "@"})}, {"Revenue": ("sum", {"number_format": "yyyy"})},
    ],
    "name": [None, "", 123, "a" * 300],
    "layout": ["grid", "", None],
    "classic": ["yes", 1],
    "subtotals": ["no", {"Nope": False}, {"Region": "x"}, None, 1],
    "subtotal_position": ["middle", "", 1],
    "subtotal_function": ["median", "", None, "sum", "count", "bogus"],
    "style": ["NoSuchStyle", "", None, 5],
    "currency_symbol": ["", None, 5, "€" * 20],
    "row_header_caption": [5, ""],
    "grand_total_row": ["no", None],
    "refresh_on_open": ["no"],
    "values_on_rows": ["yes"],
}  # fmt: skip
# Inputs that are valid, so that "accepted" is correct for them.
VALID = {
    ("values", "{'Revenue': 'SUM'}"), ("name", "'Bad/Name'"), ("name", "'P'"),
    ("layout", "'COMPACT'"), ("layout", "'Tabular'"), ("subtotal_position", "'TOP'"),
}  # fmt: skip


def _classify(fn: Any) -> tuple[str, str]:
    try:
        fn()
    except PivotError as e:
        return "pivoterror", f"{type(e).__name__}: {str(e)[:110]}"
    except FileNotFoundError as e:
        return "not-found", str(e)[:110]
    except (TypeError, ValueError) as e:
        return "typeerr", f"{type(e).__name__}: {str(e)[:110]}"
    except Exception as e:  # noqa: BLE001
        return "BUG", f"{type(e).__name__}: {str(e)[:110]}"
    return "ACCEPTED", ""


def bad_arguments(folder: Path) -> list[tuple[str, str, str]]:
    """Run every bad input. Returns (outcome, label, message) rows."""
    warnings.simplefilter("ignore")
    book = folder / "sales.xlsx"
    sales(book)
    out: list[tuple[str, str, str]] = []

    def run(label: str, fn: Any) -> None:
        outcome, message = _classify(fn)
        out.append((outcome, label, message))

    for key, values in BAD.items():
        for v in values:
            wb = openpyxl.load_workbook(book)
            kw = dict(BASE_KW)
            kw[key] = v
            run(
                f"add {key}={v!r}"[:80],
                lambda wb=wb, kw=kw: xlpivot.add(wb["Data"], target=wb["Summary"]["A3"], **kw),
            )
    for key, v in (("values", {"Revenue": "SUM"}), ("name", "Bad/Name"), ("name", "P"),
                   ("layout", "COMPACT"), ("layout", "Tabular"), ("subtotal_position", "TOP")):  # fmt: skip
        wb = openpyxl.load_workbook(book)
        kw = dict(BASE_KW)
        kw[key] = v
        run(
            f"valid {key}={v!r}",
            lambda wb=wb, kw=kw: xlpivot.add(wb["Data"], target=wb["Summary"]["A3"], **kw),
        )
    for label, source, target in [
        ("source=None", None, "A3"), ("source=list", [[1]], "A3"), ("target=None", "Data", None),
        ("target overlaps source", "Data", "overlap"), ("target other wb", "Data", "other"),
        ("empty source", "empty", "A3"), ("header only", "hdr", "A3"), ("dup headers", "dup", "A3"),
        ("blank header", "blankh", "A3"), ("target XFD1048576", "Data", "far"),
    ]:  # fmt: skip
        wb = openpyxl.load_workbook(book)
        wb.create_sheet("E")
        wb.create_sheet("H").append(["Region", "Revenue"])
        dup = wb.create_sheet("D")
        dup.append(["Region", "Region", "Revenue"])
        dup.append(["a", "b", 1])
        blank = wb.create_sheet("B")
        blank.append(["Region", None, "Revenue"])
        blank.append(["a", 2, 1])
        src = {
            "Data": wb["Data"],
            "empty": wb["E"],
            "hdr": wb["H"],
            "dup": dup,
            "blankh": blank,
        }.get(source if isinstance(source, str) else "", source)
        tgt = {
            "A3": wb["Summary"]["A3"], "overlap": wb["Data"]["B2"],
            "other": openpyxl.Workbook().active["A1"], "far": wb["Summary"]["XFD1048576"],
        }.get(target if isinstance(target, str) else "", target)  # fmt: skip
        run("add " + label, lambda s=src, t=tgt: xlpivot.add(s, target=t, **BASE_KW))
    wb = openpyxl.load_workbook(book)
    xlpivot.add(wb["Data"], target=wb["Summary"]["A3"], **BASE_KW)
    run(
        "add same name twice",
        lambda: xlpivot.add(wb["Data"], target=wb["Summary"]["H3"], **BASE_KW),
    )
    run(
        "add overlapping pivot",
        lambda: xlpivot.add(
            wb["Data"],
            target=wb["Summary"]["A4"],
            rows=["Region"],
            values={"Revenue": "sum"},
            name="Q",
        ),
    )
    (folder / "notx.xlsx").write_text("hello")
    (folder / "empty.xlsx").write_bytes(b"")
    (folder / "adir.xlsx").mkdir()
    for label, p in [("missing", folder / "nope.xlsx"), ("not zip", folder / "notx.xlsx"),
                     ("empty file", folder / "empty.xlsx"), ("dir", folder / "adir.xlsx"),
                     ("None", None), ("int", 5)]:  # fmt: skip
        run("check " + label, lambda p=p: xlpivot.check(p))  # type: ignore[arg-type]
        run("refresh " + label, lambda p=p: xlpivot.refresh(p))  # type: ignore[arg-type]
    run("refresh out=dir", lambda: xlpivot.refresh(book, folder / "adir.xlsx"))
    run("refresh out=missing dir", lambda: xlpivot.refresh(book, folder / "nope" / "x.xlsx"))
    run("refresh no pivots", lambda: xlpivot.refresh(book, folder / "copy.xlsx"))
    run(
        "save to missing dir", lambda: xlpivot.save(openpyxl.Workbook(), folder / "nope" / "x.xlsx")
    )
    run("save None wb", lambda: xlpivot.save(None, folder / "x.xlsx"))  # type: ignore[arg-type]
    try:
        import pandas as pd
    except ImportError:
        return out
    df = pd.read_excel(book, sheet_name="Data")
    o = folder / "o.xlsx"
    values = {"Revenue": "sum"}
    for label, call in [
        ("no values", lambda: xlpivot.from_dataframe(df, o, values=None, rows=["Region"])),  # type: ignore[arg-type]
        ("bad col", lambda: xlpivot.from_dataframe(df, o, values={"Nope": "sum"}, rows=["Region"])),
        ("not a frame", lambda: xlpivot.from_dataframe([1, 2], o, values={"a": "sum"}, rows=["b"])),  # type: ignore[arg-type]
        ("empty frame", lambda: xlpivot.from_dataframe(pd.DataFrame(columns=["Region", "Revenue"]), o, values=values, rows=["Region"])),
        ("same sheet names", lambda: xlpivot.from_dataframe(df, o, values=values, rows=["Region"], data_sheet="X", pivot_sheet="X")),
        ("bad target", lambda: xlpivot.from_dataframe(df, o, values=values, rows=["Region"], target="ZZZ")),
        ("unknown option", lambda: xlpivot.from_dataframe(df, o, values=values, rows=["Region"], colour="red")),  # type: ignore[call-arg]
        ("sheet name too long", lambda: xlpivot.from_dataframe(df, o, values=values, rows=["Region"], data_sheet="x" * 40)),
        ("int col names", lambda: xlpivot.from_dataframe(pd.DataFrame({0: ["a"], 1: [2]}), o, values={1: "sum"}, rows=[0])),
    ]:  # fmt: skip
        run("from_dataframe " + label, call)
    return out


def libreoffice_differences(
    ok: list[dict[str, Any]], soffice: str, folder: Path
) -> tuple[list[str], int]:
    """Pivots whose numbers LibreOffice does not reproduce. Every number xlpivot wrote must be in
    LibreOffice's own rebuild of the pivot. Pivots that use one field twice in values are skipped,
    because LibreOffice repeats the first function for the second."""
    import csv
    import subprocess

    filt = "csv:Text - txt - csv (StarCalc):44,34,76,1,,0,false,true,false,false,false,-1"
    differ: list[str] = []
    compared = 0
    for entry in ok:
        fields = [v[0] for v in entry["kw"]["values"]]
        if entry["kw"].get("show_values_as") or entry["kw"].get("group_dates"):
            continue  # LibreOffice reproduces neither Show values as nor date grouping
        if len(fields) != len(set(fields)):
            continue
        path: Path = entry["path"]
        compared += 1
        subprocess.run(
            [soffice, "--headless", f"-env:UserInstallation=file://{folder}/profile",
             "--convert-to", filt, "--outdir", str(folder), str(path)],
            check=True, capture_output=True, timeout=180,
        )  # fmt: skip
        rebuilt: list[float] = []
        with open(folder / f"{path.stem}-S.csv", newline="", encoding="utf-8") as handle:
            for row in csv.reader(handle):
                for text in row:
                    try:
                        rebuilt.append(float(text.replace(",", "")))
                    except ValueError:
                        pass
        ours = [
            float(c.value)
            for r in openpyxl.load_workbook(path)["S"].iter_rows()
            for c in r
            if isinstance(c.value, (int, float))
            and not isinstance(c.value, bool)
            and c.data_type == "n"
        ]
        # LibreOffice shows a numeric code column as TRUE when a boolean field sits under it, so
        # the code labels (101 and 205) are left out of the comparison, as in the oracle.
        kw = entry["kw"]
        if "Code" in kw["rows"] + kw["columns"] + kw["filters"]:
            ours = [v for v in ours if v not in (101.0, 205.0)]
        pool = list(rebuilt)
        missing = []
        for v in ours:
            hit = next(
                (i for i, w in enumerate(pool) if abs(w - v) <= 1e-6 * max(1.0, abs(v))), None
            )
            if hit is None:
                missing.append(v)
            else:
                pool.pop(hit)
        if missing:
            differ.append(f"{path.name}: LibreOffice lacks {missing[:5]} {entry['kw']}")
    return differ, compared


__all__ = [
    "bad_arguments",
    "fuzz",
    "fuzz_sorting",
    "libreoffice_differences",
    "oracle",
    "os",
    "datetime",
]


# ---------------------------------------------------------------- dashboards

_CAPTIONS = {"sum": "Sum", "average": "Average", "count": "Count", "min": "Min", "max": "Max"}


def _dash_data(rng: random.Random, folder: Path, tag: str) -> tuple[Path, list[dict[str, Any]]]:
    """A random CSV of categories, a date and numbers, and its rows as Python values."""
    cats = {
        name: [f"{name[:2]}{i}" for i in range(rng.randint(2, 5))]
        for name in rng.sample(["Region", "Channel", "Product", "Team"], rng.randint(2, 3))
    }
    negative = rng.random() < 0.3
    rows = []
    for _ in range(rng.randint(30, 120)):
        day = datetime.date(2026, 1, 1) + datetime.timedelta(days=rng.randint(0, 400))
        row: dict[str, Any] = {"Date": day}
        row.update({k: rng.choice(v) for k, v in cats.items()})
        row["Revenue"] = rng.randint(-50 if negative else 5, 500)
        row["Units"] = rng.randint(1, 40)
        rows.append(row)
    path = folder / f"dash_{tag}.csv"
    heads = ["Date", *cats, "Revenue", "Units"]
    with open(path, "w", newline="") as handle:
        import csv

        writer = csv.writer(handle)
        writer.writerow(heads)
        for row in rows:
            writer.writerow([row[h].isoformat() if h == "Date" else row[h] for h in heads])
    return path, rows


def _dash_spec(rng: random.Random, csv_name: str, rows: list[dict[str, Any]]) -> dict[str, Any]:
    cats = [h for h in rows[0] if h not in ("Date", "Revenue", "Units")]
    negative = any(r["Revenue"] < 0 for r in rows)
    kpis, seen = [], set()
    for _ in range(rng.randint(1, 4)):
        field_, func = rng.choice(["Revenue", "Units"]), rng.choice(list(_CAPTIONS))
        if (field_, func) not in seen:
            seen.add((field_, func))
            kpis.append({"label": f"{func} {field_}", "value": f"{field_}:{func}:number"})
    charts: list[dict[str, Any]] = []
    group: dict[str, list[str]] | None = None
    for i in range(rng.randint(1, 5)):
        kind = rng.choice(["column", "bar", "line", "pie"])
        by_date = kind == "line" and rng.random() < 0.7
        chart: dict[str, Any] = {"title": f"Chart {i}", "type": kind}
        if by_date:
            group = {"Date": rng.sample(["years", "quarters", "months"], 1)}  # any level
            chart["rows"], chart["group_dates"] = "Date", group
        else:
            chart["rows"] = rng.choice(cats)
        count = 1 if kind == "pie" else rng.randint(1, 2)
        if kind == "pie" and negative:
            kind = chart["type"] = "column"
            count = 1
        chart["values"] = [f"{f}:sum" for f in rng.sample(["Revenue", "Units"], count)]
        if rng.random() < 0.5:
            chart["data_labels"] = True
            if kind != "pie":
                chart["label_position"] = rng.choice(
                    ["outside_end", "inside_end", "center"]
                    if kind != "line"
                    else ["above", "below"]
                )
        if rng.random() < 0.4:
            chart["legend"] = rng.choice(["right", "left", "top", "bottom", False])
        if kind != "pie":
            for key in ("x_title", "y_title"):
                if rng.random() < 0.4:
                    chart[key] = key
            if rng.random() < 0.3:
                chart["gridlines"] = False
            if kind != "line" and count == 2 and rng.random() < 0.5:
                chart["grouping"] = rng.choice(["stacked", "percent"])
        if chart["rows"] != "Date" and rng.random() < 0.3:
            names = sorted({r[chart["rows"]] for r in rows})
            if len(names) > 2:
                chart["hide_items"] = {chart["rows"]: [rng.choice(names)]}
        charts.append(chart)
    chosen = {name for c in charts for name in c.get("hide_items", {})}
    fields = [
        f
        for f in [*cats, *(["Months (Date)"] if group and "months" in group["Date"] else [])]
        if f not in chosen
    ]
    slicers = rng.sample(fields, rng.randint(0, min(2, len(fields))))
    return {
        "output": "d.xlsx",
        "theme": rng.choice(["ocean", "slate", "forest", "mono"]),
        "sources": {"sales": {"path": csv_name, "parse_dates": ["Date"]}},
        "dashboard": {
            "title": "Random",
            "kpis": kpis,
            "charts": charts,
            "slicers": slicers,
            "columns": rng.randint(1, 3),
        },
    }


def _expected_kpi(rows: list[dict[str, Any]], value: str) -> float:
    field_, func = value.split(":")[:2]
    xs = [r[field_] for r in rows]
    return {
        "sum": sum(xs),
        "count": len(xs),
        "average": sum(xs) / len(xs),
        "min": min(xs),
        "max": max(xs),
    }[func]


def _tile_values(path: Path) -> dict[str, float]:
    with zipfile.ZipFile(path) as z:
        xml = z.read("xl/worksheets/sheet1.xml").decode()
    found = re.findall(r'<f>GETPIVOTDATA\("([^"]+)"[^<]*</f><v>([^<]+)</v>', xml)
    return {caption: float(v) for caption, v in found}


def _dashboard_problem(path: Path, spec: dict[str, Any], rows: list[dict[str, Any]]) -> str | None:
    section = spec["dashboard"]
    report = xlpivot.check(path)
    if not report.ok:
        return f"check: {str(report)[:1500]}"
    tiles = _tile_values(path)
    for kpi in section["kpis"]:
        field_, func = kpi["value"].split(":")[:2]
        caption = f"{_CAPTIONS[func]} of {field_}"
        want = _expected_kpi(rows, kpi["value"])
        if caption not in tiles or abs(tiles[caption] - want) > 1e-6 * max(1, abs(want)):
            return f"tile {caption}: {tiles.get(caption)} against {want}"
    with zipfile.ZipFile(path) as z:
        names = z.namelist()
        for n in names:
            if n.endswith((".xml", ".rels")):
                try:
                    import xml.dom.minidom

                    xml.dom.minidom.parseString(z.read(n))
                except Exception as exc:  # noqa: BLE001
                    return f"{n} is not XML: {exc}"
            if n.startswith(("xl/pivotCache/pivotCacheDef", "xl/pivotTables/pivotTable")):
                if _duplicate_extension(z.read(n)):
                    return f"{n} has two extensions with one URI"
        caches = [
            n for n in names if re.fullmatch(r"xl/pivotCache/pivotCacheDefinition\d+\.xml", n)
        ]
        if len(caches) != 1:
            return f"{len(caches)} caches for one source"
        pivots = len([n for n in names if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", n)])
        for n in names:
            if n.startswith("xl/slicerCaches/"):
                count = len(re.findall(r"<pivotTable ", z.read(n).decode()))
                if count != pivots:
                    return f"{n} reaches {count} of {pivots} pivots"
        for n in names:
            if n.startswith("xl/slicerCaches/"):
                flags = re.findall(r"<i x=\"\d+\"([^/]*)/>", z.read(n).decode())
                if not flags or any('s="1"' not in f for f in flags):
                    return f"{n} does not show every item"
        charts = [n for n in names if re.fullmatch(r"xl/charts/chart\d+\.xml", n)]
        if len(charts) != len(section["charts"]):
            return f"{len(charts)} charts for {len(section['charts'])}"
        if sum(n.startswith("xl/slicerCaches/") for n in names) != len(section["slicers"]):
            return "the slicer caches do not match the slicers"
        for n in charts:
            xml_text = z.read(n).decode()
            if "<pivotSource>" not in xml_text or "<strCache>" not in xml_text:
                return f"{n} is not tied to its pivot or has no cached values"
    return None


def _changed_only_pivot_parts(before: Path, after: Path) -> str | None:
    with zipfile.ZipFile(before) as a, zipfile.ZipFile(after) as b:
        if a.namelist() != b.namelist():
            return "the parts changed"
        for n in a.namelist():
            moved = n.startswith(
                ("xl/pivotTables/", "xl/pivotCache/", "xl/slicerCaches/", "xl/worksheets/sheet")
            )
            if not moved and a.read(n) != b.read(n):
                return f"{n} changed"
    return None


def fuzz_dashboards(n: int, seed: int, folder: Path) -> dict[str, Any]:
    """Random dashboards: tiles against an independent calculation, structure, and refresh."""
    rng = random.Random(seed)
    result: dict[str, Any] = {"ok": [], "refused": 0, "bugs": []}
    warnings.simplefilter("ignore")
    for k in range(n):
        path, rows = _dash_data(rng, folder, f"{seed}_{k}")
        spec = _dash_spec(rng, path.name, rows)
        out = folder / f"dash_{seed}_{k}.xlsx"
        try:
            xlpivot.build_report(spec, out=out, base_dir=folder)
        except PivotError as exc:
            result["refused"] += 1
            result["bugs"].append({"k": k, "stage": "build", "err": str(exc)[:1500], "spec": spec})
            continue
        except Exception as exc:  # noqa: BLE001
            result["bugs"].append({"k": k, "stage": "build", "err": f"{type(exc).__name__}: {exc}"})
            continue
        problem = _dashboard_problem(out, spec, rows)
        if problem:
            result["bugs"].append({"k": k, "stage": "check", "err": problem, "spec": spec})
            continue
        edited = folder / f"dash_{seed}_{k}_edited.xlsx"
        with zipfile.ZipFile(out) as z:
            parts = {name: z.read(name) for name in z.namelist()}
        data_part = next(
            name
            for name in parts
            if re.fullmatch(r"xl/worksheets/sheet\d+\.xml", name) and b"<tableParts" in parts[name]
        )
        column = "E" if "Channel" in rows[0] or True else "E"
        letters = [chr(ord("A") + i) for i in range(len(rows[0]))]
        revenue_col = letters[list(rows[0]).index("Revenue")]
        pattern = rf'(<c r="{revenue_col}2"[^>]*><v>)([^<]*)(</v>)'
        match = re.search(pattern.encode(), parts[data_part])
        if match is None:
            result["ok"].append(out)
            continue
        new_value = int(float(match.group(2))) + 1000
        parts[data_part] = re.sub(
            pattern.encode(), rf"\g<1>{new_value}\g<3>".encode(), parts[data_part], count=1
        )
        rows[0]["Revenue"] = new_value
        _ = column
        if rng.random() < 0.7:  # a category that the data did not have before
            cat = next(h for h in rows[0] if h not in ("Date", "Revenue", "Units"))
            col = letters[list(rows[0]).index(cat)]
            parts[data_part], n_sub = re.subn(
                rf'<c r="{col}2"[^>]*?(?:/>|>.*?</c>)'.encode(),
                rf'<c r="{col}2" t="inlineStr"><is><t>NewItem</t></is></c>'.encode(),
                parts[data_part],
                count=1,
                flags=re.DOTALL,
            )
            if n_sub:
                rows[0][cat] = "NewItem"
        with zipfile.ZipFile(edited, "w", zipfile.ZIP_DEFLATED) as z:
            for name, blob in parts.items():
                z.writestr(name, blob)
        refreshed = folder / f"dash_{seed}_{k}_refreshed.xlsx"
        try:
            report = xlpivot.refresh(edited, refreshed)
        except Exception as exc:  # noqa: BLE001
            result["bugs"].append(
                {"k": k, "stage": "refresh", "err": f"{type(exc).__name__}: {exc}"}
            )
            continue
        if not report.ok:
            result["bugs"].append(
                {"k": k, "stage": "refresh", "err": str(report)[:1500], "spec": spec}
            )
            continue
        problem = _dashboard_problem(refreshed, spec, rows) or _changed_only_pivot_parts(
            edited, refreshed
        )
        if problem:
            result["bugs"].append({"k": k, "stage": "after refresh", "err": problem})
            continue
        result["ok"].append(out)
        result.setdefault("refreshed", []).append(refreshed)
    return result


# ---------------------------------------------------------------- charts and slicers, refreshed


def _chart_slicer_book(rng: random.Random, path: Path) -> None:
    """A workbook with random pivots, charts over some of them and slicers over the fields."""
    fields = ["Region", "Quarter", "Channel", "Product"]
    wb = openpyxl.Workbook()
    data = wb.active
    data.title = "Data"
    data.append([*fields, "Revenue", "Units"])
    names = {
        "Region": ["East", "West", "North", "South"],
        "Quarter": ["Q1", "Q2", "Q3"],
        "Channel": ["Online", "Store"],
        "Product": ["Widget", "Gadget", "Gizmo"],
    }
    for _ in range(rng.randint(12, 40)):
        data.append(
            [rng.choice(names[f]) for f in fields] + [rng.randint(-50, 400), rng.randint(1, 30)]
        )
    ws = wb.create_sheet("Summary")
    pivots = []
    row = 3
    for i in range(rng.randint(2, 4)):
        on_rows = rng.choice(fields)
        cols = [rng.choice([f for f in fields if f != on_rows])] if rng.random() < 0.3 else []
        info = xlpivot.add(
            data,
            target=ws[f"A{row}"],
            name=f"P{i + 1}",
            rows=[on_rows],
            columns=cols,
            values={"Revenue": rng.choice(["sum", "sum", "average", "max"])},
        )
        pivots.append((info, bool(cols)))
        row += 14
    for n, (info, has_columns) in enumerate(pivots):
        if rng.random() < 0.7:
            kind = rng.choice(["column", "bar", "line"] + ([] if has_columns else ["pie"]))
            options: dict[str, Any] = {
                "kind": kind,
                "anchor": f"{chr(ord('H') + 10 * (n % 2))}{3 + 16 * (n // 2)}",
                "data_labels": rng.random() < 0.5,
                "legend": rng.choice([None, False, "bottom", "right", "top"]),
            }
            if options["data_labels"] and rng.random() < 0.6:
                options["label_format"] = rng.choice(["#,##0", "$#,##0.00", "0.0"])
            if kind != "pie":
                if rng.random() < 0.5:
                    options["x_title"] = "Category"
                    options["y_title"] = "Amount"
                if rng.random() < 0.3:
                    options["y_min"] = -100
                    options["y_max"] = rng.choice([500, 1000])
            xlpivot.add_chart(ws, info, **options)
    for k, field in enumerate(rng.sample(fields, rng.randint(1, 3))):
        owner = rng.choice(pivots)[0]
        xlpivot.add_slicer(
            ws,
            owner,
            field,
            anchor=f"{chr(ord('A') + 2 * k + 12)}2",
            connect=[p for p, _r in pivots if p is not owner],
        )
    xlpivot.save(wb, path)


def _refresh_variants(path: Path, folder: Path, tag: str) -> list[Path]:
    """The file refreshed three ways: nothing changed, one amount changed, one new item."""
    with zipfile.ZipFile(path) as z:
        base = {name: z.read(name) for name in z.namelist()}
    data_part = next(
        n for n in base if n.startswith("xl/worksheets/sheet") and b"<t>Units</t>" in base[n]
    )
    variants: dict[str, dict[str, bytes]] = {"same": dict(base)}
    amount = dict(base)
    amount[data_part], done = re.subn(
        rb'(<c r="E2"[^>]*>)<v>[^<]*</v>', rb"\g<1><v>777</v>", base[data_part], count=1
    )
    if done:
        variants["amount"] = amount
    item = dict(base)
    item[data_part], done = re.subn(
        rb'<c r="A2"[^>]*?(?:/>|>.*?</c>)',
        b'<c r="A2" t="inlineStr"><is><t>NewItem</t></is></c>',
        base[data_part],
        count=1,
        flags=re.DOTALL,
    )
    if done:
        variants["new item"] = item
    made = []
    for label, parts in variants.items():
        src = folder / f"cs_{tag}_{label.replace(' ', '')}_in.xlsx"
        with zipfile.ZipFile(src, "w", zipfile.ZIP_DEFLATED) as z:
            for name, blob in parts.items():
                z.writestr(name, blob)
        out = folder / f"cs_{tag}_{label.replace(' ', '')}.xlsx"
        xlpivot.refresh(src, out)
        made.append(out)
    return made


def fuzz_charts_slicers(n: int, seed: int, folder: Path) -> dict[str, Any]:
    """Random charts and slicers, built and refreshed three ways: every file must stay whole."""
    rng = random.Random(seed)
    result: dict[str, Any] = {"ok": [], "refreshed": [], "bugs": []}
    warnings.simplefilter("ignore")
    for k in range(n):
        path = folder / f"cs_{seed}_{k}.xlsx"
        try:
            _chart_slicer_book(rng, path)
        except PivotError as exc:
            result["bugs"].append({"k": k, "stage": "build", "err": str(exc)[:1500]})
            continue
        except Exception as exc:  # noqa: BLE001
            result["bugs"].append({"k": k, "stage": "build", "err": f"{type(exc).__name__}: {exc}"})
            continue
        try:
            files = [path] + _refresh_variants(path, folder, f"{seed}_{k}")
        except Exception as exc:  # noqa: BLE001
            result["bugs"].append(
                {"k": k, "stage": "refresh", "err": f"{type(exc).__name__}: {exc}"}
            )
            continue
        for i, item in enumerate(files):
            report = xlpivot.check(item)
            with zipfile.ZipFile(item) as z:
                broken = [
                    nm
                    for nm in z.namelist()
                    if nm.endswith((".xml", ".rels")) and not _well_formed(z.read(nm))
                ]
            if not report.ok or report.problems or broken:
                result["bugs"].append(
                    {
                        "k": k,
                        "stage": ("build", "same", "amount", "new item")[i],
                        "err": str(report)[:400] + str(broken),
                    }
                )
        result["ok"].append(path)
        result["refreshed"].extend(files[1:])
    return result


def _well_formed(blob: bytes) -> bool:
    import xml.dom.minidom

    try:
        xml.dom.minidom.parseString(blob)
    except Exception:  # noqa: BLE001
        return False
    return True
