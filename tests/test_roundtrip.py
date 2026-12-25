"""openpyxl keeps every pivot on load and save, and pandas sees the computed numbers."""

import openpyxl
import pandas as pd
import pytest
from conftest import read_zip

import xlpivot


def test_openpyxl_load_and_save_keeps_every_pivot(built, tmp_path):
    path, wb = built
    expected = len(wb["Summary"]._pivots)
    again = openpyxl.load_workbook(path)
    assert len(again["Summary"]._pivots) == expected
    out = tmp_path / "again.xlsx"
    again.save(out)
    names = read_zip(out).namelist()
    assert (
        sum(n.startswith("xl/pivotTables/pivotTable") and n.endswith(".xml") for n in names)
        == expected
    )
    report = xlpivot.check(out)
    assert len(report.pivots) == expected
    assert report.ok


def test_shared_cache_survives_a_round_trip(tmp_path):
    from conftest import _two_pivots

    path = tmp_path / "a.xlsx"
    _two_pivots().save(path)
    out = tmp_path / "b.xlsx"
    openpyxl.load_workbook(path).save(out)
    names = read_zip(out).namelist()
    assert sum(n.startswith("xl/pivotCache/pivotCacheDefinition") for n in names) == 1


def test_pandas_sees_the_computed_values(tmp_path):
    from conftest import _filter_and_columns

    path = tmp_path / "a.xlsx"
    _filter_and_columns().save(path)
    frame = pd.read_excel(path, sheet_name="Summary", header=None, skiprows=4, usecols="A:D")
    frame = frame.set_index(0)
    assert frame.loc["East", 3] == 570
    assert frame.loc["Grand Total", 3] == 1770
    assert frame.loc["West", 1] == 380


def test_pandas_matches_a_pandas_pivot(tmp_path):
    from conftest import _two_pivots

    path = tmp_path / "a.xlsx"
    _two_pivots().save(path)
    data = pd.read_excel(path, sheet_name="Data")
    sheet = pd.read_excel(path, sheet_name="Summary", header=None, skiprows=3, usecols="A:B")
    want = data.groupby("Region")["Revenue"].sum().sort_index()
    got = sheet.iloc[:3].set_index(0)[1].sort_index()
    assert got.to_dict() == want.to_dict()


@pytest.mark.parametrize("how", ["sum", "count", "average", "min", "max"])
@pytest.mark.parametrize("seed", range(6))
def test_matches_pandas_on_random_data(how, seed, tmp_path):
    import random

    from helpers import workbook

    rnd = random.Random(seed)
    keys = [rnd.choice(["a", "B", "c", "D", 3, 10, None]) for _ in range(40)]
    cols = [rnd.choice(["x", "y", "z"]) for _ in range(40)]
    nums = [
        rnd.choice([None, rnd.randint(-50, 50), round(rnd.uniform(-5, 5), 2)]) for _ in range(40)
    ]
    rows = [[k, c, n] for k, c, n in zip(keys, cols, nums, strict=True)]
    wb = workbook(rows, ["Key", "Col", "Num"])
    xlpivot.add(
        wb["Data"],
        target=wb["Summary"]["A3"],
        rows=["Key"],
        columns=["Col"],
        values={"Num": how},
        name="P",
    )
    ws = wb["Summary"]
    frame = pd.DataFrame(rows, columns=["Key", "Col", "Num"])
    frame["Key"] = ["(blank)" if k is None else str(k) for k in frame["Key"]]
    agg = {"sum": "sum", "count": "count", "average": "mean", "min": "min", "max": "max"}[how]
    expected = frame.pivot_table(
        index="Key",
        columns="Col",
        values="Num",
        aggfunc=agg,
        margins=True,
        margins_name="Grand Total",
    )
    counts = frame.pivot_table(
        index="Key",
        columns="Col",
        values="Num",
        aggfunc="count",
        margins=True,
        margins_name="Grand Total",
    ).fillna(0)
    labels = [ws.cell(r, 1).value for r in range(5, ws.max_row + 1)]
    heads = [ws.cell(4, c).value for c in range(2, ws.max_column + 1)]
    assert sorted(map(str, labels)) == sorted(map(str, expected.index))
    assert sorted(heads) == sorted(expected.columns)
    for r, label in enumerate(labels, start=5):
        for c, head in enumerate(heads, start=2):
            if counts.loc[str(label), head] == 0:
                assert ws.cell(r, c).value is None  # no numbers in the group: Excel shows nothing
            else:
                assert ws.cell(r, c).value == pytest.approx(float(expected.loc[str(label), head]))
