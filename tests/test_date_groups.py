"""Grouping dates by years, quarters and months, compared with pivots Excel for Mac built.

For each case Excel built a pivot over the usual test data plus a Date column, then grouped the
date items with Group Field. The cells, the pivot definition and the cache fields Excel added
for each level must equal what xlpivot writes.
"""

import datetime as dt
import io
import json
import pathlib
import re
import zipfile

import openpyxl
import pytest
from helpers import BASE, HEAD, normal, workbook

import xlpivot
from xlpivot import PivotValidationError, UnsupportedPivotFeature

REF = json.loads((pathlib.Path(__file__).parent / "golden/date_groups.json").read_text())
SPREAD = [44967, 45066, 45153, 45260, 45306, 45351, 45366, 45383, 45473, 45477, 45565, 45657]
MID = [45352, 45380, 45400, 45422, 45450, 45470, 45489, 45500, 45510, 45515, 45520, 45523]
DEC = [*SPREAD[:11], 45621]
V1 = {"Revenue": "sum"}
Y, Q, M = "years", "quarters", "months"
CASES = {
    "g01_months": (SPREAD, dict(rows=["Date"]), [M]),
    "g02_years": (SPREAD, dict(rows=["Date"]), [Y]),
    "g03_quarters": (SPREAD, dict(rows=["Date"]), [Q]),
    "g04_years_months": (SPREAD, dict(rows=["Date"]), [Y, M]),
    "g05_years_quarters": (SPREAD, dict(rows=["Date"]), [Y, Q]),
    "g06_yqm": (SPREAD, dict(rows=["Date"]), [Y, Q, M]),
    "g07_quarters_months": (SPREAD, dict(rows=["Date"]), [Q, M]),
    "g08_months_col": (SPREAD, dict(rows=["Region"], columns=["Date"]), [M]),
    "g09_years_col_region_rows": (SPREAD, dict(rows=["Region"], columns=["Date"]), [Y]),
    "g10_region_then_years": (SPREAD, dict(rows=["Region", "Date"]), [Y]),
    "g11_years_then_region": (SPREAD, dict(rows=["Date", "Region"]), [Y]),
    "g12_midyear_years": (MID, dict(rows=["Date"]), [Y]),
    "g13_midyear_months": (MID, dict(rows=["Date"]), [M]),
    "g14_midyear_ym": (MID, dict(rows=["Date"]), [Y, M]),
    "g15_two_values": (
        SPREAD,
        dict(rows=["Date"], values={"Revenue": "sum", "Units": "sum"}),
        [Y, Q],
    ),  # fmt: skip
    "g16_years_nogrand": (
        SPREAD,
        dict(rows=["Date"], grand_total_row=False, grand_total_column=False),
        [Y],
    ),  # fmt: skip
    "g17_decend": (DEC, dict(rows=["Date"]), [Y]),
}
assert set(CASES) == set(REF), set(CASES) ^ set(REF)
EPOCH = dt.datetime(1899, 12, 30)


def source(serials):
    days = [EPOCH + dt.timedelta(days=s) for s in serials]
    wb = workbook([[*r, d] for r, d in zip(BASE, days, strict=True)], [*HEAD, "Date"])
    for cell in wb["Data"]["G"][1:]:
        cell.number_format = "yyyy\\-mm\\-dd"
    return wb


def build(case):
    serials, options, levels = CASES[case]
    wb = source(serials)
    options = {"values": V1, **options}
    xlpivot.add(
        wb["Data"], target=wb["Summary"]["A3"], name="PivotTable1", group_dates={"Date": levels},
        **options,
    )  # fmt: skip
    return wb


def zipped(wb):
    buf = io.BytesIO()
    wb.save(buf)
    return zipfile.ZipFile(buf)


@pytest.mark.parametrize("case", sorted(CASES))
def test_matches_excel(case):
    wb = build(case)
    got = {
        c.coordinate: c.value for r in wb["Summary"].iter_rows() for c in r if c.value is not None
    }
    assert got == REF[case]["cells"]
    z = zipped(wb)
    xml = z.read("xl/pivotTables/pivotTable1.xml").decode()
    want = REF[case]["xml"]
    for tag in ("location", "rowFields", "rowItems", "colFields", "colItems"):
        pattern = r"<location[^>]*/>" if tag == "location" else rf"<{tag}[ >].*?</{tag}>"
        found = re.search(pattern, xml, re.S)
        if tag == "location":
            continue
        assert (found[0] if found else None) == want[tag], tag
    fields = re.search(r"<pivotFields.*?</pivotFields>", xml, re.S)[0]
    assert normal(fields) == normal(want["pivotFields"])
    cache = z.read("xl/pivotCache/pivotCacheDefinition1.xml").decode()
    tail = re.search(r"<cacheFields.*?</cacheFields>", cache, re.S)[0]
    tail = tail[tail.index('<cacheField name="Date"') :]
    assert normal(tail) == normal(want["cacheFields"])
    records = z.read("xl/pivotCache/pivotCacheRecords1.xml").decode()
    assert re.findall(r"<r>(.*?)</r>", records, re.S) == want["records"]


@pytest.mark.parametrize("case", sorted(CASES))
def test_current_and_survives_refresh_and_resave(case, tmp_path):
    path = tmp_path / "g.xlsx"
    build(case).save(path)
    assert xlpivot.check(path).ok, str(xlpivot.check(path))
    assert "not checked" not in str(xlpivot.check(path))
    before = [[c.value for c in r] for r in openpyxl.load_workbook(path)["Summary"].iter_rows()]
    assert xlpivot.refresh(path).ok
    after = [[c.value for c in r] for r in openpyxl.load_workbook(path)["Summary"].iter_rows()]
    assert before == after
    resaved = tmp_path / "o.xlsx"
    openpyxl.load_workbook(path).save(resaved)
    assert xlpivot.check(resaved).ok


def test_levels_in_any_case_and_order_and_refusals():
    wb = source(SPREAD)

    def go(**kw):
        wb2 = source(SPREAD)
        return xlpivot.add(
            wb2["Data"], target=wb2["Summary"]["A3"], name="P", rows=["Date"], values=V1, **kw
        )

    go(group_dates={"Date": ["MONTHS", "Years"]})
    with pytest.raises(PivotValidationError, match="'years', 'quarters' or 'months'"):
        go(group_dates={"Date": ["weeks"]})
    with pytest.raises(PivotValidationError, match="twice"):
        go(group_dates={"Date": ["years", "Years"]})
    with pytest.raises(PivotValidationError, match="no level"):
        go(group_dates={"Date": []})
    with pytest.raises(PivotValidationError, match="not a row or column field"):
        go(group_dates={"Region": ["years"]})
    with pytest.raises(UnsupportedPivotFeature, match="more than one date"):
        go(group_dates={"Date": ["years"], "Other": ["years"]})
    with pytest.raises(UnsupportedPivotFeature, match="outline, tabular"):
        go(group_dates={"Date": ["years"]}, layout="tabular")
    with pytest.raises(UnsupportedPivotFeature, match="sorting a grouped"):
        go(group_dates={"Date": ["years"]}, sort={"Date": "descending"})
    with pytest.raises(PivotValidationError, match="Region"):
        xlpivot.add(
            wb["Data"], target=wb["Summary"]["A3"], name="Q", rows=["Region"], values=V1,
            group_dates={"Region": ["years"]},
        )  # fmt: skip
    assert wb is not None


def test_dates_with_blanks_or_times_cannot_be_grouped():
    for edit, match in (
        (lambda ws: setattr(ws["G3"], "value", None), "blanks"),
        (lambda ws: setattr(ws["G3"], "value", dt.datetime(2024, 1, 1, 6)), "time of day"),
    ):
        wb = source(SPREAD)
        edit(wb["Data"])
        with pytest.raises(UnsupportedPivotFeature, match=match):
            xlpivot.add(
                wb["Data"], target=wb["Summary"]["A3"], name="P", rows=["Date"], values=V1,
                group_dates={"Date": ["years"]},
            )  # fmt: skip


def test_pivots_on_one_source_with_different_grouping_get_their_own_caches(tmp_path):
    import zipfile

    wb = source(SPREAD)
    before = len(wb.sheetnames)
    xlpivot.add(
        wb["Data"], target=wb["Summary"]["A3"], name="A", rows=["Date"], values=V1,
        group_dates={"Date": ["years"]},
    )  # fmt: skip
    xlpivot.add(wb["Data"], target=wb["Summary"]["J3"], name="B", rows=["Region"], values=V1)
    xlpivot.add(
        wb["Data"], target=wb["Summary"]["S3"], name="C", rows=["Date"], values=V1,
        group_dates={"Date": ["years", "months"]},
    )  # fmt: skip
    xlpivot.add(
        wb["Data"], target=wb["Summary"]["AB3"], name="D", rows=["Date", "Region"], values=V1,
        group_dates={"Date": ["years"]},
    )  # fmt: skip
    path = tmp_path / "caches.xlsx"
    wb.save(path)
    names = zipfile.ZipFile(path).namelist()
    assert len([n for n in names if n.startswith("xl/pivotCache/pivotCacheDefinition")]) == 3
    assert len(wb.sheetnames) == before  # no second data sheet
    assert xlpivot.check(path).ok
    assert xlpivot.refresh(path, tmp_path / "again.xlsx").ok


def test_two_pivots_on_one_source_can_group_the_same_way():
    wb = source(SPREAD)
    xlpivot.add(
        wb["Data"], target=wb["Summary"]["A3"], name="A", rows=["Date"], values=V1,
        group_dates={"Date": ["years"]},
    )  # fmt: skip
    xlpivot.add(
        wb["Data"], target=wb["Summary"]["J3"], name="B", rows=["Date", "Region"], values=V1,
        group_dates={"Date": ["years"]},
    )  # fmt: skip


def test_too_many_fields_after_grouping_names_the_fields_the_grouping_made():
    wb = source(SPREAD)
    with pytest.raises(UnsupportedPivotFeature) as raised:
        xlpivot.add(
            wb["Data"], target=wb["Summary"]["A3"], name="P",
            rows=["Region", "Quarter", "Channel", "Product", "Date"], values=V1,
            group_dates={"Date": ["years", "quarters", "months"]},
        )  # fmt: skip
    text = str(raised.value)
    assert "turns 'Date' into three fields (Years, Quarters, Months)" in text
    assert "so the rows have seven fields" in text
    assert "at most six row fields" in text
    with pytest.raises(
        UnsupportedPivotFeature, match="the columns have three fields: Channel, Years, Months"
    ):
        xlpivot.add(
            wb["Data"], target=wb["Summary"]["A3"], name="P", rows=["Region"],
            columns=["Channel", "Date"], values=V1, group_dates={"Date": ["years", "months"]},
        )  # fmt: skip
