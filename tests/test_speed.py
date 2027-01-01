"""A pivot over a large source must not take long to build, check or refresh.

0.10.0 re-aggregated the total, column or row for every cell, so a percent pivot over 200,000
rows took about ten minutes. The limits below are about ten times what a laptop needs.
"""

import datetime as dt
import random
import sys
import time

import openpyxl

import xlpivot

ROWS = 100_000

# Coverage traces every line, and on Python 3.12 that makes the same code about five times
# slower, depending on how the functions are laid out. A traced run gets wider limits. They
# are still far below the ten minutes of the 0.10.0 problem.
SLOWDOWN = 8 if "coverage" in sys.modules else 1


def big_workbook():
    rng = random.Random(2)
    wb = openpyxl.Workbook()
    data = wb.active
    data.title = "Data"
    data.append(["Region", "Product", "Day", "Revenue"])
    day0 = dt.datetime(2024, 1, 1)
    for _ in range(ROWS):
        data.append(
            [
                f"R{rng.randint(0, 49)}",
                f"P{rng.randint(0, 199)}",
                day0 + dt.timedelta(days=rng.randint(0, 29)),
                rng.random() * 100,
            ]
        )
    for (cell,) in data.iter_rows(min_row=2, min_col=3, max_col=3):
        cell.number_format = "yyyy-mm-dd"
    wb.create_sheet("Summary", 0)
    return wb, data


def test_show_values_as_builds_checks_and_refreshes_quickly(tmp_path):
    wb, data = big_workbook()
    start = time.perf_counter()
    xlpivot.add(
        data, target=wb["Summary"]["A3"], name="P", rows=["Region", "Product"], columns=["Day"],
        values={"Revenue": "sum"}, show_values_as={"Revenue": "percent_of_column"},
    )  # fmt: skip
    built = time.perf_counter() - start
    path = tmp_path / "big.xlsx"
    wb.save(path)
    assert built < 15 * SLOWDOWN, f"add took {built:.1f} s"
    start = time.perf_counter()
    assert xlpivot.check(path).ok
    checked = time.perf_counter() - start
    assert checked < 30 * SLOWDOWN, f"check took {checked:.1f} s"
    start = time.perf_counter()
    assert xlpivot.refresh(path).ok
    refreshed = time.perf_counter() - start
    assert refreshed < 60 * SLOWDOWN, f"refresh took {refreshed:.1f} s"


def test_six_row_fields_over_100000_rows_build_check_and_refresh_quickly(tmp_path):
    rng = random.Random(4)
    wb = openpyxl.Workbook()
    data = wb.active
    data.title = "Data"
    names = [f"C{i}" for i in range(1, 8)]
    data.append([*names, "Revenue"])
    for _ in range(ROWS):
        data.append([f"{n}{rng.randint(0, 2)}" for n in names] + [rng.random() * 100])
    wb.create_sheet("Summary")
    start = time.perf_counter()
    xlpivot.add(
        data, target=wb["Summary"]["A3"], name="P", rows=names[:6], values={"Revenue": "sum"},
        hide_items={"C1": "C10"}, filters=["C7"], filter_values={"C7": ["C70", "C71"]},
    )  # fmt: skip
    built = time.perf_counter() - start
    path = tmp_path / "six.xlsx"
    wb.save(path)
    assert built < 20 * SLOWDOWN, f"add took {built:.1f} s"
    start = time.perf_counter()
    assert xlpivot.check(path).ok
    assert time.perf_counter() - start < 40 * SLOWDOWN
    start = time.perf_counter()
    assert xlpivot.refresh(path).ok
    assert time.perf_counter() - start < 80 * SLOWDOWN
