"""Open every pivot file in Excel for Windows, refresh its pivots, and compare the cells.

Runs inside Windows with pywin32. For each .xlsx in the folder:
  1. read the pivot parts from the package (how many pivots, and each location),
  2. open the file read-only in Excel's normal load mode,
  3. record every pivot's TableRange2 address and Value2,
  4. refresh every pivot, record again, and compare the two grids and, when expected.json is
     there, Excel's grid with the values stored in the file,
  5. close without saving.

Status per file:
  SAME       Excel loaded every pivot and the refresh changed no cell.
  DIFFERENT  the refresh changed a cell or an address, or Excel loaded fewer pivots than the file.
  REPAIRED   the normal load failed but Excel's repair load opened the file. In the Excel window
             this is the "We found a problem with some content" prompt.
  ERROR      the file did not open even with repair, or holds no pivot, or COM failed.
  HUNG       the file took longer than the time limit. Only the Excel process this script
             started is killed, and the next file gets a new one.

Control files (control__*) check the checker: the broken one must come out REPAIRED or ERROR, the
one Excel builds itself must come out SAME, and the two with a wrong stored number (one of them
refreshes on open) must come out DIFFERENT. If any of them fails, the run fails.

Usage: python excel_check.py INPUT_FOLDER OUTPUT_FOLDER [--limit SECONDS]
"""

from __future__ import annotations

import argparse
import csv
import json
import math
import os
import platform
import re
import subprocess
import sys
import threading
import time
import zipfile
from typing import Any

import pythoncom
import win32com.client
import win32process

XL_NORMAL_LOAD, XL_REPAIR_FILE = 0, 1
CONTROL_BROKEN = "control__broken.xlsx"
CONTROL_REFERENCE = "control__excel-built.xlsx"
CONTROL_STALE = "control__stale.xlsx"
CONTROL_STALE_ON_OPEN = "control__stale-on-open.xlsx"
ERRORS = {
    "#DIV/0!": -2146826281,
    "#N/A": -2146826246,
    "#NAME?": -2146826259,
    "#NULL!": -2146826288,
    "#NUM!": -2146826252,
    "#REF!": -2146826265,
    "#VALUE!": -2146826273,
}
BUSY = -2147418111  # RPC_E_CALL_REJECTED: Excel is busy, for example refreshing on open


class Excel:
    """One Excel process that this script started, and the means to stop only that one."""

    def __init__(self) -> None:
        self.app = win32com.client.DispatchEx("Excel.Application")
        self.app.Visible = False
        self.app.DisplayAlerts = False
        self.app.AskToUpdateLinks = False
        self.app.EnableEvents = False
        self.pid = win32process.GetWindowThreadProcessId(self.app.Hwnd)[1]
        self.version = f"{self.app.Version} build {self.app.Build}"

    def kill(self) -> None:
        subprocess.run(
            ["taskkill", "/F", "/T", "/PID", str(self.pid)], capture_output=True, check=False
        )

    def quit(self) -> None:
        try:
            self.app.Quit()
        except Exception:  # noqa: BLE001
            self.kill()


def package_pivots(path: str) -> list[str]:
    """The location of every pivot table part in the package."""
    refs = []
    with zipfile.ZipFile(path) as z:
        for name in sorted(z.namelist()):
            if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", name):
                m = re.search(r'<location ref="([A-Z]+\d+(?::[A-Z]+\d+)?)"', z.read(name).decode())
                refs.append(m.group(1) if m else "?")
    return refs


def patient(call: Any, seconds: float = 60.0) -> Any:
    """Call Excel, and wait while it is busy. A pivot that refreshes on open keeps Excel busy."""
    end = time.monotonic() + seconds
    while True:
        try:
            return call()
        except pythoncom.com_error as exc:
            if exc.args[0] != BUSY or time.monotonic() > end:
                raise
            time.sleep(0.5)


def grid_of(rng: Any) -> list[list[Any]]:
    value = rng.Value2
    if not isinstance(value, tuple):
        value = ((value,),)
    return [list(row) for row in value]


def hash_cells(wb: Any, limit: int = 400) -> int:
    """Numbers that show as #### because their column is too narrow, in the pivots as opened."""
    shown = 0
    for ws in wb.Worksheets:
        for i in range(1, ws.PivotTables().Count + 1):
            rng = ws.PivotTables(i).TableRange1
            grid = grid_of(rng)
            seen = 0
            for r, line in enumerate(grid, start=1):
                for c, value in enumerate(line, start=1):
                    if isinstance(value, int | float) and not isinstance(value, bool):
                        seen += 1
                        if seen > limit:
                            break
                        if _text_is_hashes(rng, r, c):
                            shown += 1
    return shown


def _text_is_hashes(rng: Any, r: int, c: int) -> bool:
    """Whether the cell shows ``####``. Excel sometimes refuses Text for a moment, so try again."""
    for attempt in range(5):
        try:
            return set(str(rng.Cells(r, c).Text)) == {"#"}  # not #DIV/0!
        except AttributeError:
            if attempt == 4:
                raise
            time.sleep(0.5)
    return False


def read_pivots(wb: Any) -> list[dict[str, Any]]:
    """Every pivot with its whole range (TableRange2, with filters) and its body (TableRange1)."""
    found = []
    for ws in wb.Worksheets:
        for i in range(1, ws.PivotTables().Count + 1):
            pt = ws.PivotTables(i)
            found.append(
                {
                    "sheet": ws.Name,
                    "name": pt.Name,
                    "address": pt.TableRange2.Address.replace("$", ""),
                    "cells": grid_of(pt.TableRange2),
                    "body": grid_of(pt.TableRange1),
                }
            )
    return found


def refresh_all(wb: Any) -> None:
    for ws in wb.Worksheets:
        for i in range(1, ws.PivotTables().Count + 1):
            ws.PivotTables(i).RefreshTable()


def same(a: Any, b: Any) -> bool:
    if isinstance(b, dict):  # an expected error value, which Excel reports as an integer code
        return a == ERRORS.get(b.get("error", ""))
    if a is None or b is None:
        return a is None and b is None
    if isinstance(a, str) or isinstance(b, str):
        return a == b
    if isinstance(a, bool) or isinstance(b, bool):
        return isinstance(a, bool) and isinstance(b, bool) and a == b
    try:
        x, y = float(a), float(b)
    except (TypeError, ValueError):
        return a == b
    if x == y:  # also equal error codes, which come back as the same integer
        return True
    return math.isclose(x, y, rel_tol=1e-9, abs_tol=0.0)


def compare(before: list[dict[str, Any]], after: list[dict[str, Any]]) -> list[str]:
    problems: list[str] = []
    if len(before) != len(after):
        return [f"{len(before)} pivots before the refresh, {len(after)} after"]
    for b, a in zip(before, after, strict=True):
        tag = f"{b['sheet']}!{b['name']}"
        if b["address"] != a["address"]:
            problems.append(f"{tag}: range {b['address']} became {a['address']}")
            continue
        for r, (rb, ra) in enumerate(zip(b["cells"], a["cells"], strict=True)):
            for c, (vb, va) in enumerate(zip(rb, ra, strict=True)):
                if not same(vb, va):
                    problems.append(f"{tag} row {r + 1} column {c + 1}: {vb!r} became {va!r}")
    return problems


def compare_expected(expected: list[dict[str, Any]], after: list[dict[str, Any]]) -> list[str]:
    """Excel's pivot body after the refresh against the values stored in the file.

    The body is TableRange1, which is the range the file's location names. The filter cells above
    it are compared only before and after the refresh. Pivots are matched by sheet and name.
    """
    problems: list[str] = []
    if len(expected) != len(after):
        return [f"the file stores {len(expected)} pivots, Excel has {len(after)}"]
    by_name = {(a["sheet"], a["name"]): a for a in after}
    for e in expected:
        tag = f"{e['sheet']}!{e['name']}"
        a = by_name.get((e["sheet"], e["name"]))
        if a is None:
            problems.append(f"{tag}: Excel has no pivot of that name")
            continue
        if len(e["cells"]) != len(a["body"]) or any(
            len(x) != len(y) for x, y in zip(e["cells"], a["body"], strict=True)
        ):
            problems.append(f"{tag}: the stored range is not the size of Excel's pivot body")
            continue
        for r, (re_, ra) in enumerate(zip(e["cells"], a["body"], strict=True)):
            for c, (ve, va) in enumerate(zip(re_, ra, strict=True)):
                if not same(va, ve):
                    problems.append(
                        f"{tag} row {r + 1} column {c + 1}: stored {ve!r}, Excel has {va!r}"
                    )
    return problems


def open_workbook(excel: Excel, path: str) -> tuple[Any, str]:
    """Open read-only. Returns (workbook, how) where how is 'normal' or 'repaired'."""
    args = (path, 0, True)
    pad = (None,) * 11
    try:
        return patient(lambda: excel.app.Workbooks.Open(*args, *pad, XL_NORMAL_LOAD)), "normal"
    except pythoncom.com_error:
        return excel.app.Workbooks.Open(*args, *pad, XL_REPAIR_FILE), "repaired"


XL_SUM = -4157
STATS = {"slicers": 0, "pivots_filtered": 0, "charts": 0}
TILE = re.compile(r'<c r="([A-Z]+\d+)"[^>]*><f>GETPIVOTDATA[^<]*</f><v>([^<]+)</v>')


def _close(a: Any, b: Any) -> bool:
    return (
        isinstance(a, (int, float))
        and isinstance(b, (int, float))
        and math.isclose(a, b, rel_tol=1e-9, abs_tol=1e-6)
    )


def _series_total(chart: Any, k: int) -> float:
    return float(sum(v for v in chart.SeriesCollection(k).Values if v is not None))


def _chart_problems(wb: Any) -> list[str]:
    """Each chart stays bound to its pivot, with a series per value field and matching totals."""
    problems = []
    for ws in wb.Worksheets:
        for co in ws.ChartObjects():
            chart = co.Chart
            STATS["charts"] += 1
            try:
                pt = chart.PivotLayout.PivotTable
            except pythoncom.com_error:
                problems.append(f"{co.Name} on {ws.Name} is not tied to a pivot table")
                continue
            wanted = pt.DataFields.Count
            try:  # several value fields add a "Values" field to the columns
                values_name = pt.DataPivotField.Name
            except pythoncom.com_error:
                values_name = None
            has_columns = any(
                pt.ColumnFields(i).Name != values_name for i in range(1, pt.ColumnFields.Count + 1)
            )
            if has_columns and pt.DataBodyRange is not None:
                # one series for each column item of each value field
                grand = wanted if pt.ColumnGrand else 0
                wanted = max(pt.DataBodyRange.Columns.Count - grand, 1)
            got = chart.SeriesCollection().Count
            if got != wanted:
                problems.append(
                    f"{co.Name} has {got} series for {wanted} value fields of {pt.Name}"
                )
                continue
            body = pt.DataBodyRange
            if body is None:
                continue
            rows = body.Rows.Count
            for k in range(1, 1 if has_columns else wanted + 1):
                df = pt.DataFields(k)
                if df.Function != XL_SUM or not pt.ColumnGrand:
                    continue
                total = body.Cells(rows, k).Value2
                if total is None:  # every record is filtered out: an empty pivot totals 0
                    total = 0.0
                if not _close(_series_total(chart, k), total):
                    problems.append(f"{co.Name} series {k} does not add up to {pt.Name}")
    return problems


def _tile_problems(wb: Any, path: str) -> list[str]:
    """Each KPI tile reads, after the refresh, what the file stored for it."""
    with zipfile.ZipFile(path) as z:
        xml = z.read("xl/worksheets/sheet1.xml").decode()
    ws = wb.Worksheets(1)
    problems = []
    for cell, stored in TILE.findall(xml):
        now = ws.Range(cell).Value2
        if not _close(now, float(stored)):
            problems.append(f"tile {cell} is {now} after the refresh, the file stored {stored}")
    return problems


def _slicer_problems(wb: Any) -> list[str]:
    """Select one item in each slicer: every connected pivot and chart must follow."""
    problems = []
    for i in range(1, wb.SlicerCaches.Count + 1):
        cache = wb.SlicerCaches(i)
        items = cache.SlicerItems
        if items.Count < 2:
            continue
        for j in range(1, items.Count + 1):
            items(j).Selected = j == 1
        wb.Application.CalculateUntilAsyncQueriesDone()
        STATS["slicers"] += 1
        for p in range(1, cache.PivotTables.Count + 1):
            pt = cache.PivotTables(p)
            field = cache.SourceName
            try:
                shown = [it.Name for it in pt.PivotFields(field).VisibleItems]
            except pythoncom.com_error:
                continue  # the field is not on an axis of this pivot
            STATS["pivots_filtered"] += 1
            if len(shown) > 1 or (shown and shown[0] != items(1).Name):
                problems.append(f"{cache.Name}: {pt.Name} still shows {shown}")
        problems += [f"{cache.Name} selected: {m}" for m in _chart_problems(wb)]
        for j in range(1, items.Count + 1):
            items(j).Selected = True
    return problems


def dashboard_problems(wb: Any, path: str) -> list[str]:
    return _tile_problems(wb, path) + _chart_problems(wb) + _slicer_problems(wb)


def check_one(
    excel: Excel, path: str, expected: list[dict[str, Any]] | None = None
) -> dict[str, Any]:
    result: dict[str, Any] = {"status": "ERROR", "details": "", "pivots": 0}
    wb = None
    try:
        in_package = package_pivots(path)
        wb, how = open_workbook(excel, path)
        before = patient(lambda: read_pivots(wb))
        result["pivots"] = len(before)
        if how == "repaired":
            result.update(status="REPAIRED", details="Excel opened the file only in repair mode")
            return result
        if not before:
            result["details"] = f"no pivot table loaded ({len(in_package)} in the file)"
            return result
        if len(before) != len(in_package):
            result.update(
                status="DIFFERENT",
                details=f"Excel loaded {len(before)} pivots, the file holds {len(in_package)}",
            )
            return result
        name = os.path.basename(path)
        hashes = 0
        if not name.startswith(("legacy__", "control__")):  # older files have no widths set
            hashes = patient(lambda: hash_cells(wb))
        result["hashes"] = hashes
        patient(lambda: refresh_all(wb))
        after = patient(lambda: read_pivots(wb))
        problems = compare(before, after)
        if hashes:
            problems.append(f"{hashes} numbers show as #### when the file opens")
        if expected is not None:  # also what the file stores, which a refresh-on-open hides
            problems += compare_expected(expected, after)
        if name.startswith(("dashboard__", "chartslicer__")):
            for key in STATS:
                STATS[key] = 0
            problems += patient(
                lambda: (
                    dashboard_problems(wb, path)
                    if name.startswith("dashboard__")
                    else _chart_problems(wb) + _slicer_problems(wb)
                )
            )
            result["dashboard_checks"] = dict(STATS)
        if problems:
            result.update(status="DIFFERENT", details="; ".join(problems[:5]))
            result["changed_cells"] = len(problems)
        else:
            result["status"] = "SAME"
    except pythoncom.com_error as exc:
        detail = exc.args[2][2] if len(exc.args) > 2 and exc.args[2] else str(exc)
        result["details"] = f"COM error {exc.args[0]}: {detail}"
    except Exception as exc:  # noqa: BLE001
        result["details"] = f"{type(exc).__name__}: {exc}"
    finally:
        if wb is not None:
            try:
                wb.Close(False)
            except Exception:  # noqa: BLE001
                pass
    return result


def make_excel_built_control(excel: Excel, folder: str) -> None:
    """A pivot Excel builds itself, from the pivot cache on up. It must come out SAME."""
    wb = excel.app.Workbooks.Add()
    try:
        data = wb.Worksheets(1)
        data.Name = "Data"
        rows = [
            ("Region", "Quarter", "Product", "Revenue", "Units"),
            ("East", "Q1", "Widget", 100, 10),
            ("East", "Q2", "Gadget", 150, 12),
            ("West", "Q1", "Widget", 300, 20),
            ("West", "Q2", "Gadget", 80, 6),
            ("North", "Q1", "Gadget", 90, 7),
            ("North", "Q2", "Widget", 140, 10),
        ]
        for r, row in enumerate(rows, 1):
            for c, v in enumerate(row, 1):
                data.Cells(r, c).Value = v
        summary = wb.Worksheets.Add()
        summary.Name = "Summary"
        cache = wb.PivotCaches().Create(1, "Data!R1C1:R7C5")  # xlDatabase
        pt = cache.CreatePivotTable(summary.Range("A3"), "ExcelBuilt")
        pt.PivotFields("Region").Orientation = 1  # row
        pt.PivotFields("Quarter").Orientation = 2  # column
        pt.AddDataField(pt.PivotFields("Revenue"), "Sum of Revenue", -4157)  # xlSum
        wb.SaveAs(os.path.join(folder, CONTROL_REFERENCE), 51)
    finally:
        wb.Close(False)


def run(folder: str, out: str, limit: int) -> int:
    pythoncom.CoInitialize()
    os.makedirs(out, exist_ok=True)
    stored: dict[str, Any] = {}
    if os.path.exists(os.path.join(folder, "expected.json")):
        with open(os.path.join(folder, "expected.json"), encoding="utf-8") as f:
            stored = json.load(f)
    excel = Excel()
    info = {
        "excel": excel.version,
        "compared_with_stored_values": len(stored),
        "windows": platform.platform(),
        "machine": platform.machine(),
        "python": platform.python_version(),
    }
    make_excel_built_control(excel, folder)
    files = sorted(f for f in os.listdir(folder) if f.lower().endswith(".xlsx"))
    results = []
    for name in files:
        path = os.path.join(folder, name)
        state: dict[str, Any] = {}

        def watchdog(e: Excel = excel, s: dict[str, Any] = state) -> None:
            s["hung"] = True
            e.kill()

        timer = threading.Timer(limit, watchdog)
        started = time.time()
        timer.start()
        res = check_one(excel, path, stored.get(name))
        timer.cancel()
        if state.get("hung"):
            res = {"status": "HUNG", "details": f"no answer within {limit} s", "pivots": 0}
            excel = Excel()  # the one that hung is gone
        res.update(file=name, group=name.split("__")[0], seconds=round(time.time() - started, 2))
        results.append(res)
        print(f"{res['status']:9} {name} {res['details'][:100]}", flush=True)
    excel.quit()

    by_name = {r["file"]: r for r in results}
    controls = {
        "broken_is_caught": by_name.get(CONTROL_BROKEN, {}).get("status") in ("REPAIRED", "ERROR"),
        "excel_built_is_same": by_name.get(CONTROL_REFERENCE, {}).get("status") == "SAME",
        "stale_is_different": by_name.get(CONTROL_STALE, {}).get("status") == "DIFFERENT",
        "stale_on_open_is_different": by_name.get(CONTROL_STALE_ON_OPEN, {}).get("status")
        == "DIFFERENT",
    }
    counts: dict[str, int] = {}
    for r in results:
        if not r["file"].startswith("control__"):
            counts[r["status"]] = counts.get(r["status"], 0) + 1
    groups: dict[str, dict[str, int]] = {}
    for r in results:
        g = groups.setdefault(r["group"], {})
        g[r["status"]] = g.get(r["status"], 0) + 1
    report = {
        **info,
        "controls": controls,
        "counts": counts,
        "groups": groups,
        "files": results,
    }
    with open(os.path.join(out, "results.json"), "w", encoding="utf-8") as f:
        json.dump(report, f, indent=2)
    with open(os.path.join(out, "results.csv"), "w", newline="", encoding="utf-8") as f:
        f.write(f"# Excel {excel.version}; {info['windows']}; {info['machine']}\n")
        w = csv.writer(f)
        w.writerow(["file", "group", "status", "pivots", "seconds", "details"])
        for r in results:
            w.writerow(
                [r["file"], r["group"], r["status"], r["pivots"], r["seconds"], r["details"]]
            )
    ok = all(controls.values()) and set(counts) == {"SAME"}
    return 0 if ok else 1


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("folder")
    ap.add_argument("out")
    ap.add_argument("--limit", type=int, default=120)
    ns = ap.parse_args()
    sys.exit(run(ns.folder, ns.out, ns.limit))
