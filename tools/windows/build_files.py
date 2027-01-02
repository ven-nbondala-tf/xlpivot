"""Build every file the Windows Excel check opens, from the current checkout.

Usage: python tools/windows/build_files.py OUT_FOLDER [--seed N] [--random 200]

Each file is named GROUP__name.xlsx. The groups are:
    pack     the Windows check pack (make_written_files.py)
    layout   the 56 layouts compared with Excel for Mac (tests/golden/layouts-excel)
    grid     the 18 layout grids Excel refreshed (tests/golden/layouts)
    dates    grouped dates, values on rows and show values as cases, built as their tests build them
    random   random audit pivots, built with a seed that is printed
    refreshed  files `xlpivot.refresh` wrote after the source changed (charts and formulas kept)
    caches   several pivots on one data sheet with different date grouping (one cache each)
    legacy   files written by xlpivot 0.12.0 and 0.6.0, kept in tests/golden/legacy
    cli      files made by `xlpivot build` from a CSV, an Excel and a parquet source
    report   the example report specs in examples/reports, built with build_report
    dashboard  the example dashboards and random ones (charts, slicers, KPI tiles)
    control  two controls: a broken file and a pivot Excel builds itself (made on Windows)
"""

from __future__ import annotations

import argparse
import contextlib
import datetime as dt
import io
import json
import pathlib
import random
import shutil
import subprocess
import sys
import tempfile
import warnings

ROOT = pathlib.Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(ROOT / "tests"))
warnings.simplefilter("ignore")

import openpyxl  # noqa: E402
from openpyxl.utils import get_column_letter  # noqa: E402

import xlpivot  # noqa: E402


def save(wb_or_buffer: object, out: pathlib.Path, group: str, name: str) -> None:
    target = out / f"{group}__{name}.xlsx"
    if isinstance(wb_or_buffer, openpyxl.Workbook):
        xlpivot.save(wb_or_buffer, target)
    else:
        target.write_bytes(wb_or_buffer.getvalue())  # type: ignore[attr-defined]


def build_pack(out: pathlib.Path) -> int:
    with tempfile.TemporaryDirectory() as tmp:
        subprocess.run(
            [sys.executable, str(ROOT / "tools/windows/make_written_files.py"), tmp],
            check=True,
            capture_output=True,
        )
        files = sorted(pathlib.Path(tmp).glob("*.xlsx"))
        for f in files:
            shutil.copy(f, out / f"pack__{f.stem}.xlsx")
    return len(files)


def build_layouts(out: pathlib.Path) -> int:
    import test_layouts_reference as t

    for name, case in t.DATA["cases"].items():
        save(t.build(case["spec"]), out, "layout", name)
    return len(t.DATA["cases"])


def build_grids(out: pathlib.Path) -> int:
    import test_layouts_excel as t
    from helpers import workbook

    for name in sorted(t.GRIDS):
        shape, mode = name.split("_")
        wb = workbook()
        xlpivot.add(
            wb["Data"], target=wb["Summary"]["A3"], name="P", **t.SHAPES[shape], **t.MODES[mode]
        )
        save(wb, out, "grid", name)
    return len(t.GRIDS)


def build_cases(out: pathlib.Path) -> int:
    import test_date_groups as dg
    import test_show_values_as as sv
    import test_values_on_rows as vr

    n = 0
    for name in sorted(dg.CASES):
        save(dg.build(name), out, "dates", name)
        n += 1
    for name in sorted(vr.CASES):
        save(vr.build(**vr.CASES[name]), out, "vor", name)
        n += 1
    for name in sorted(sv.CASES):
        save(sv.build(name), out, "show", name)
        n += 1
    return n


def build_random(out: pathlib.Path, count: int, seed: int) -> int:
    import audit_support as a

    with tempfile.TemporaryDirectory() as tmp:
        a.fuzz(int(count * 1.25) + 5, seed, pathlib.Path(tmp))  # some requests are refused
        made = [
            f for f in sorted(pathlib.Path(tmp).glob("*.xlsx")) if not f.stem.endswith(("-r", "-o"))
        ][:count]
        for f in made:
            shutil.copy(f, out / f"random__{f.stem}.xlsx")
    return len(made)


def build_caches(out: pathlib.Path, count: int, seed: int) -> int:
    """Pivots on one data sheet with different date grouping, Excel gives each grouping a cache."""
    rnd = random.Random(seed)
    made = 0
    layouts = [
        ("same-sheet", [["years"], ["years", "months"], None], True),
        ("own-sheets", [["years", "quarters"], ["quarters"], ["months"]], False),
    ]
    for name, groupings, same_sheet in layouts:
        wb = openpyxl.Workbook()
        data = wb.active
        assert data is not None
        data.title = "Data"
        data.append(["Region", "Channel", "Day", "Units", "Revenue"])
        for _ in range(120):
            data.append(
                [
                    rnd.choice(["North", "South", "East"]),
                    rnd.choice(["Web", "Shop"]),
                    dt.datetime(2024, 1, 1) + dt.timedelta(days=rnd.randint(0, 800)),
                    rnd.randint(1, 50),
                    round(rnd.uniform(5, 500), 2),
                ]
            )
        for r in range(2, 122):
            data.cell(r, 3).number_format = "yyyy-mm-dd"
        first = wb.create_sheet("Summary")
        for i, levels in enumerate(groupings):
            sheet = first if same_sheet else wb.create_sheet(f"Summary{i}")
            where = f"{get_column_letter(i * 10 + 1)}3" if same_sheet else "A3"
            options = (
                {"rows": ["Day"], "group_dates": {"Day": levels}}
                if levels
                else {"rows": ["Region"]}
            )
            xlpivot.add(
                data,
                target=sheet[where],
                name=f"Group{i}",
                columns=["Channel"],
                values=[("Units", "sum"), ("Revenue", "sum", "currency")],
                **options,  # type: ignore[arg-type]
            )
        xlpivot.save(wb, out / f"caches__{name}.xlsx")
        made += 1
    import audit_support as a

    with tempfile.TemporaryDirectory() as tmp:
        a.fuzz_several(count * 3, seed, pathlib.Path(tmp))
        files = sorted(
            f for f in pathlib.Path(tmp).glob("m*.xlsx") if not f.stem.endswith(("-r", "-o"))
        )[:count]
        for f in files:
            shutil.copy(f, out / f"caches__{f.stem}.xlsx")
            made += 1
    return made


def build_refreshed(out: pathlib.Path, count: int, seed: int) -> int:
    """Files written by `refresh`: Excel must refresh them to the numbers they already hold."""
    import audit_support as a

    made = 0
    with tempfile.TemporaryDirectory() as tmp:
        a.fuzz(count * 3, seed + 1, pathlib.Path(tmp))
        for f in sorted(pathlib.Path(tmp).glob("*-r.xlsx"))[:count]:
            shutil.copy(f, out / f"refreshed__{f.stem}.xlsx")
            made += 1
    sys.path.insert(0, str(ROOT / "tests"))
    import test_refresh_excel_built as eb

    with tempfile.TemporaryDirectory() as tmp:
        path = eb.edited(pathlib.Path(tmp))
        xlpivot.refresh(path, out / "refreshed__excel-built-chart-cf.xlsx")
        slicer = eb.slicer_edited(pathlib.Path(tmp), new_region=False)
        xlpivot.refresh(slicer, out / "refreshed__excel-built-slicer.xlsx")
        made += 2
    return made


_DUE = [dt.datetime(2024, 3, 1), dt.datetime(2024, 6, 15), dt.datetime(2024, 9, 30)]


def _max_cases() -> dict[str, dict[str, object]]:
    """Pivots at the largest sizes, and with chosen filter values and hidden items."""
    cat = [f"C{i}" for i in range(1, 11)]
    every = [(f, a) for f in ("N1", "N2") for a in ("sum", "count", "average", "min", "max")]
    cases: dict[str, dict[str, object]] = {}
    for layout in ("compact", "outline", "tabular"):
        cases[f"{layout}_r6"] = dict(rows=cat[:6], values=[("N1", "sum")], layout=layout)
        cases[f"{layout}_r6c2v3"] = dict(
            rows=cat[:6], columns=cat[6:8], values=every[:3], layout=layout
        )
        cases[f"{layout}_r4c2v10"] = dict(
            rows=cat[:4], columns=cat[4:6], values=every, layout=layout
        )
        cases[f"{layout}_r1c2v10"] = dict(
            rows=cat[:1], columns=cat[1:3], values=every, layout=layout
        )
        cases[f"{layout}_r6c1v10"] = dict(
            rows=cat[:6], columns=cat[6:7], values=every, layout=layout
        )
        cases[f"{layout}_sel"] = dict(
            rows=cat[:3], columns=cat[3:4], filters=cat[4:6], values=every[:2], layout=layout,
            filter_values={"C5": "C5x", "C6": ["C6a", "C6b"]},
            hide_items={"C2": "C2a", "C4": "C4b"},
        )  # fmt: skip
        cases[f"{layout}_sel_pct"] = dict(
            rows=cat[:2], columns=cat[2:3], filters=cat[3:4], values=[("N1", "sum")],
            layout=layout, filter_values={"C4": "C4a"}, hide_items={"C1": "C1y"},
            show_values_as={("N1", "sum"): "percent_of_total"},
        )  # fmt: skip
    for n in (3, 5, 8):
        cases[f"filters{n}"] = dict(rows=cat[:2], filters=cat[2 : 2 + n], values=[("N1", "sum")])
        cases[f"filters{n}_sel"] = dict(
            rows=cat[:1], filters=cat[1 : 1 + n], values=[("N1", "sum")],
            filter_values={cat[1]: ["C2a", "C2b"], cat[2]: "C3x"},
        )  # fmt: skip
    cases["sel_single_row_hidden"] = dict(
        rows=["C1"], values=[("N1", "sum")], hide_items={"C1": ["C1x"]}
    )
    cases["dates_r6"] = dict(
        rows=["C1", "C2", "C3", "Day"],
        values=[("N1", "sum")],
        group_dates={"Day": ["years", "quarters", "months"]},
    )
    cases["dates_r6_sel"] = dict(
        rows=["C1", "C2", "C3", "Day"], filters=["C4"], values=[("N1", "sum")],
        group_dates={"Day": ["years", "quarters", "months"]},
        filter_values={"C4": ["C4a", "C4b"]}, hide_items={"C2": "C2c"},
    )  # fmt: skip
    due = _DUE
    cases["blank_filter"] = dict(
        rows=["C1"], filters=["Paid"], values=[("N1", "sum")], filter_values={"Paid": None}
    )
    cases["bool_filter"] = dict(
        rows=["C1"], filters=["Paid"], values=[("N1", "sum")], filter_values={"Paid": True}
    )
    cases["bool_and_blank_filter"] = dict(
        rows=["C1"], filters=["Paid"], values=[("N1", "sum")], filter_values={"Paid": [False, None]}
    )
    cases["bool_text_filter"] = dict(
        rows=["C1"], filters=["Paid"], values=[("N1", "sum")], filter_values={"Paid": "true"}
    )
    cases["blank_text_filter"] = dict(
        rows=["C1"], filters=["Paid"], values=[("N1", "sum")], filter_values={"Paid": "(blank)"}
    )
    cases["date_filter"] = dict(
        rows=["C1"], filters=["Due"], values=[("N1", "sum")], filter_values={"Due": due[1]}
    )
    cases["date_and_blank_filter"] = dict(
        rows=["C1"], filters=["Due"], values=[("N1", "sum")], filter_values={"Due": [due[0], None]}
    )
    cases["date_text_filter"] = dict(
        rows=["C1"], filters=["Due"], values=[("N1", "sum")], filter_values={"Due": "2024-06-15"}
    )
    cases["hide_blank_row"] = dict(rows=["Paid"], values=[("N1", "sum")], hide_items={"Paid": None})
    cases["hide_bool_column"] = dict(
        rows=["C1"], columns=["Paid"], values=[("N1", "sum")], hide_items={"Paid": False}
    )
    cases["hide_date_row"] = dict(
        rows=["Due"], values=[("N1", "sum")], hide_items={"Due": [due[0], None]}
    )
    cases["blank_filter_percent"] = dict(
        rows=["C1"], columns=["Paid"], filters=["Due"], values=[("N1", "sum")],
        filter_values={"Due": None}, show_values_as={("N1", "sum"): "percent_of_total"},
    )  # fmt: skip
    cases["sel_dates"] = dict(
        rows=["Day"], filters=["C1"], values=[("N1", "sum")], filter_values={"C1": "C1y"},
        group_dates={"Day": ["years", "months"]},
    )  # fmt: skip
    return cases


def build_max(out: pathlib.Path) -> int:
    cases = _max_cases()
    for name, kw in cases.items():
        rnd = random.Random(7)
        wb = openpyxl.Workbook()
        data = wb.active
        assert data is not None
        data.title = "Data"
        cats = [f"C{i}" for i in range(1, 11)]
        data.append([*cats, "Day", "N1", "N2", "Paid", "Due"])
        for _ in range(90):
            data.append(
                [f"{c}{rnd.choice('abc' if k % 2 else 'xy')}" for k, c in enumerate(cats)]
                + [
                    dt.datetime(2024, 1, 1) + dt.timedelta(days=rnd.randint(0, 700)),
                    rnd.randint(1, 500),
                    round(rnd.uniform(1, 90), 2),
                    rnd.choice([True, False, None]),
                    rnd.choice([*_DUE, None]),
                ]
            )
        for r in range(2, 92):
            data.cell(r, 11).number_format = "yyyy-mm-dd"
            data.cell(r, 15).number_format = "yyyy-mm-dd"
        summary = wb.create_sheet("Summary")
        n = len(kw.get("filters", []))  # type: ignore[arg-type]
        xlpivot.add(data, target=summary[f"A{n + 2 if n else 3}"], name="P", **kw)  # type: ignore[arg-type]
        xlpivot.save(wb, out / f"max__{name}.xlsx")
    return len(cases)


def build_legacy(out: pathlib.Path) -> int:
    files = sorted((ROOT / "tests/golden/legacy").glob("*.xlsx"))
    for f in files:
        shutil.copy(f, out / f"legacy__{f.stem}.xlsx")
    return len(files)


def build_cli(out: pathlib.Path) -> int:
    """Files made by `xlpivot build` from a CSV, a parquet and an Excel source."""
    import decimal

    from xlpivot.cli import main as cli

    rows = [
        ("East", "Q1", "2026-01-05", 100, 3, "007", "true"),
        ("West", "Q1", "2026-02-10", 250.5, 4, "008", "false"),
        ("East", "Q2", "2026-04-01", 120, 2, "009", "true"),
        ("North", "Q2", "2026-05-20", 90, 5, "010", "true"),
        ("West", "Q2", "2026-07-02", 80, 1, "011", "false"),
        ("North", "Q1", "2026-08-09", 60, 2, "012", "true"),
    ]
    head = "Region,Quarter,Date,Revenue,Units,Code,Paid"
    with tempfile.TemporaryDirectory() as tmp:
        folder = pathlib.Path(tmp)
        (folder / "sales.csv").write_text(
            head + "\n" + "\n".join(",".join(map(str, r)) for r in rows)
        )
        wb = openpyxl.Workbook()
        ws = wb.active
        assert ws is not None
        ws.title = "Orders"
        ws.append(head.split(","))
        for r in rows:
            ws.append(list(r))
        wb.save(folder / "orders.xlsx")
        sources = [str(folder / "sales.csv"), str(folder / "orders.xlsx")]
        try:
            import pyarrow as pa
            import pyarrow.parquet as pq

            pq.write_table(
                pa.table(
                    {
                        "Region": [r[0] for r in rows],
                        "Amount": pa.array(
                            [decimal.Decimal(str(r[3])) for r in rows], pa.decimal128(12, 2)
                        ),
                        "Day": pa.array([dt.date.fromisoformat(r[2]) for r in rows]),
                    }
                ),
                folder / "usage.parquet",
            )
            sources.append(str(folder / "usage.parquet"))
        except ImportError:
            pass
        runs = [
            (
                0,
                [
                    "--rows",
                    "Region",
                    "--columns",
                    "Quarter",
                    "--values",
                    "Revenue:sum:currency,Units:count",
                ],
            ),
            (
                0,
                [
                    "--rows",
                    "Region,Quarter",
                    "--values",
                    "Revenue:sum",
                    "--layout",
                    "outline",
                    "--no-subtotals",
                ],
            ),
            (
                0,
                [
                    "--parse-dates",
                    "Date",
                    "--rows",
                    "Date",
                    "--group-dates",
                    "Date:years,months",
                    "--values",
                    "Revenue:sum",
                ],
            ),
            (
                0,
                [
                    "--rows",
                    "Region",
                    "--values",
                    "Revenue:sum",
                    "--sort",
                    "Region:desc",
                    "--show-as",
                    "Revenue:percent_of_total",
                ],
            ),
            (
                0,
                [
                    "--rows",
                    "Region",
                    "--values",
                    "Revenue:sum",
                    "--refresh-on-open",
                    "--layout",
                    "tabular",
                ],
            ),
            (1, ["--sheet", "Orders", "--rows", "Region,Quarter", "--values", "Revenue:sum"]),
        ]
        n = 0
        for k, (which, opts) in enumerate(runs):
            if which == 0:
                src = sources[0]
            else:
                src = sources[1]
            if "--parse-dates" in opts and src.endswith(".xlsx"):
                continue
            target = out / f"cli__build-{k}.xlsx"
            with contextlib.redirect_stdout(io.StringIO()):
                assert cli(["build", src, *opts, "-o", str(target)]) == 0, opts
            n += 1
        if len(sources) > 2:
            target = out / "cli__build-parquet.xlsx"
            args = [
                "build",
                sources[2],
                "--rows",
                "Region",
                "--values",
                "Amount:sum",
                "-o",
                str(target),
            ]
            with contextlib.redirect_stdout(io.StringIO()):
                assert cli(args) == 0
            n += 1
    return n


def build_reports(out: pathlib.Path) -> int:
    """The example report specs, built through `xlpivot.build_report`."""
    examples = pathlib.Path(__file__).resolve().parents[2] / "examples" / "reports"
    n = 0
    for spec in sorted(examples.glob("*.yml")):
        info = xlpivot.build_report(spec, out=out / f"report__{spec.stem}.xlsx")
        n += len(info.pivots) and 1
    return n


def build_broken_control(out: pathlib.Path) -> None:
    """A good file with a duplicated cell. Excel needs to repair it before it opens."""
    import zipfile

    from helpers import workbook

    wb = workbook()
    xlpivot.add(
        wb["Data"], target=wb["Summary"]["A3"], name="P", rows=["Region"], values={"Revenue": "sum"}
    )
    good = out / "_good.xlsx"
    xlpivot.save(wb, good)
    broken = out / "control__broken.xlsx"
    with zipfile.ZipFile(good) as zin, zipfile.ZipFile(broken, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "xl/worksheets/sheet2.xml":
                text = data.decode()
                assert '<row r="2">' in text
                data = text.replace('<row r="2">', '<row r="2"><c r="A2"><v>1</v></c>', 1).encode()
            zout.writestr(item, data)
    good.unlink()


def build_stale_control(out: pathlib.Path) -> None:
    """A good file with one wrong number stored in a pivot cell. A refresh must correct it."""
    import zipfile

    from helpers import workbook

    wb = workbook()
    xlpivot.add(
        wb["Data"], target=wb["Summary"]["A3"], name="P", rows=["Region"], values={"Revenue": "sum"}
    )
    good = out / "_good.xlsx"
    xlpivot.save(wb, good)
    stale = out / "control__stale.xlsx"
    with zipfile.ZipFile(good) as zin, zipfile.ZipFile(stale, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "xl/worksheets/sheet1.xml":
                text = data.decode()
                import re

                assert re.search(r'<c r="B4"[^>]*><v>', text)
                data = re.sub(r'(<c r="B4"[^>]*><v>)[^<]*', r"\g<1>987654", text, count=1).encode()
            zout.writestr(item, data)
    good.unlink()


def build_stale_on_open_control(out: pathlib.Path) -> None:
    """A refresh-on-open file with one wrong stored number.

    Excel refreshes it while opening, so only a comparison with the stored numbers can see it.
    """
    import re
    import zipfile

    from helpers import workbook

    wb = workbook()
    xlpivot.add(
        wb["Data"],
        target=wb["Summary"]["A3"],
        name="P",
        rows=["Region"],
        values={"Revenue": "sum"},
        refresh_on_open=True,
    )
    good = out / "_good.xlsx"
    xlpivot.save(wb, good)
    stale = out / "control__stale-on-open.xlsx"
    with zipfile.ZipFile(good) as zin, zipfile.ZipFile(stale, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "xl/worksheets/sheet1.xml":
                text = data.decode()
                assert re.search(r'<c r="B4"[^>]*><v>', text)
                data = re.sub(r'(<c r="B4"[^>]*><v>)[^<]*', r"\g<1>987654", text, count=1).encode()
            zout.writestr(item, data)
    good.unlink()


def build_dashboards(out: pathlib.Path, count: int, seed: int) -> int:
    """The example dashboard specs and random dashboards, built with `build_report`."""
    import audit_support

    n = 0
    folder = ROOT / "examples" / "dashboards"
    for spec in sorted(folder.glob("*.yml")):
        xlpivot.build_report(spec, out=out / f"dashboard__{spec.stem}.xlsx")
        n += 1
    with tempfile.TemporaryDirectory() as tmp:
        made = audit_support.fuzz_dashboards(count, seed, pathlib.Path(tmp))
        for i, path in enumerate(made["ok"]):
            shutil.copyfile(path, out / f"dashboard__random-{seed}-{i}.xlsx")
            n += 1
        for i, path in enumerate(made.get("refreshed", [])):  # a new item, refreshed by xlpivot
            shutil.copyfile(path, out / f"dashboard__refreshed-{seed}-{i}.xlsx")
            n += 1
    return n


def build_chart_slicers(out: pathlib.Path, count: int, seed: int) -> int:
    """Random charts and slicers, built and then refreshed three ways."""
    import audit_support

    n = 0
    with tempfile.TemporaryDirectory() as tmp:
        made = audit_support.fuzz_charts_slicers(count, seed, pathlib.Path(tmp))
        for i, path in enumerate(made["ok"]):
            shutil.copyfile(path, out / f"chartslicer__built-{seed}-{i}.xlsx")
            n += 1
        for i, path in enumerate(made["refreshed"]):
            shutil.copyfile(path, out / f"chartslicer__refreshed-{seed}-{i}.xlsx")
            n += 1
    return n


def write_expected(out: pathlib.Path) -> int:
    """The stored value of every cell in each pivot's range, read from the files with openpyxl.

    Excel for Windows must come out with these numbers after its refresh. Excel's own pivot
    (control__excel-built) is made on Windows, so it has no entry. Files written by older
    versions are left out too, because they carry the older header captions.
    """
    from openpyxl.utils import range_boundaries
    from openpyxl.utils.datetime import to_excel

    errors = {"#DIV/0!", "#N/A", "#NAME?", "#NULL!", "#NUM!", "#REF!", "#VALUE!"}
    expected: dict[str, list[dict[str, object]]] = {}
    for path in sorted(out.glob("*.xlsx")):
        if path.name.startswith(("legacy__", "control__excel-built", "control__broken")):
            continue
        wb = openpyxl.load_workbook(path)
        pivots = []
        for ws in wb.worksheets:
            for pivot in getattr(ws, "_pivots", []):
                c0, r0, c1, r1 = range_boundaries(pivot.location.ref)
                grid: list[list[object]] = []
                for row in ws.iter_rows(min_row=r0, max_row=r1, min_col=c0, max_col=c1):
                    line: list[object] = []
                    for cell in row:
                        v = cell.value
                        if isinstance(v, (dt.datetime, dt.date)):
                            v = float(to_excel(v))
                        elif isinstance(v, str) and cell.data_type == "e" and v in errors:
                            v = {"error": v}
                        line.append(v)
                    grid.append(line)
                pivots.append({"sheet": ws.title, "name": pivot.name, "cells": grid})
        expected[path.name] = pivots
    (out / "expected.json").write_text(json.dumps(expected))
    return len(expected)


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("out")
    ap.add_argument("--seed", type=int, default=None)
    ap.add_argument("--random", type=int, default=200)
    ap.add_argument(
        "--only",
        default=None,
        help="build only this group (dashboard or chartslicer), for a quick rerun",
    )
    args = ap.parse_args()
    out = pathlib.Path(args.out)
    out.mkdir(parents=True, exist_ok=True)
    seed = args.seed if args.seed is not None else random.SystemRandom().randint(1, 10**6)
    counts = {}
    if args.only == "dashboard":
        counts = {"dashboard": build_dashboards(out, 8, seed)}
    elif args.only == "chartslicer":
        counts = {"chartslicer": build_chart_slicers(out, 8, seed)}
    else:
        counts = {
            "pack": build_pack(out),
            "layout": build_layouts(out),
            "grid": build_grids(out),
            "cases": build_cases(out),
            "random": build_random(out, args.random, seed),
            "caches": build_caches(out, 12, seed),
            "refreshed": build_refreshed(out, 20, seed),
            "legacy": build_legacy(out),
            "max": build_max(out),
            "cli": build_cli(out),
            "report": build_reports(out),
            "dashboard": build_dashboards(out, 8, seed),
            "chartslicer": build_chart_slicers(out, 8, seed),
        }
    build_broken_control(out)
    build_stale_control(out)
    build_stale_on_open_control(out)
    n_expected = write_expected(out)
    info = {
        "xlpivot": xlpivot.__version__,
        "seed": seed,
        "random_requested": args.random,
        **counts,
        "with_expected_values": n_expected,
    }
    (out / "build.json").write_text(json.dumps(info, indent=2))
    print(f"seed {seed}; xlpivot {xlpivot.__version__}; files built: {counts}")


if __name__ == "__main__":
    main()
