"""True/false values in the source, compared with pivots Excel for Mac built over the same data.

In each case Excel built the pivot over the usual test data with the Channel column replaced by
TRUE (where it was "Online") and FALSE. The cell values, the pivot definition, and the Channel
cache field and records must equal what xlpivot writes.
"""

import io
import json
import pathlib
import re
import zipfile

import openpyxl
import pytest
from helpers import BASE, workbook

import xlpivot
from xlpivot.errors import PivotValidationError, UnsupportedPivotFeature

REF = json.loads(
    (pathlib.Path(__file__).parent / "golden/booleans/excel_booleans.json").read_text()
)
V1 = {"Revenue": "sum"}
CASES = {
    "bool1_rows": dict(rows=["Channel"], values=V1),
    "bool2_cols": dict(rows=["Region"], columns=["Channel"], values=V1),
    "bool3_filter": dict(rows=["Region"], filters=["Channel"], values=V1),
    "bool4_two_rows": dict(rows=["Channel", "Product"], values=V1),
    "bool5_count": dict(rows=["Region"], values={"Channel": "count"}),
    "bool6_blank": dict(rows=["Channel"], values=V1),
}
TAGS = ("location", "rowFields", "rowItems", "colFields", "colItems", "pageFields", "dataFields")


def flags(blank_row=None):
    rows = [list(r) for r in BASE]
    for i, r in enumerate(rows):
        r[2] = None if i == blank_row else r[2] == "Online"
    return rows


def build(case):
    wb = workbook(flags(3 if case == "bool6_blank" else None))
    xlpivot.add(wb["Data"], target=wb["Summary"]["A3"], name="PivotTable1", **CASES[case])
    return wb


def parts(wb):
    buf = io.BytesIO()
    wb.save(buf)
    z = zipfile.ZipFile(buf)
    names = z.namelist()
    pivot = z.read("xl/pivotTables/pivotTable1.xml").decode()
    cache = z.read(
        next(n for n in names if re.search(r"pivotCacheDefinition\d+\.xml$", n))
    ).decode()
    records = z.read(next(n for n in names if re.search(r"pivotCacheRecords\d+\.xml$", n))).decode()
    return pivot, cache, records


@pytest.mark.parametrize("case", sorted(CASES))
def test_booleans_match_excel(case):
    wb = build(case)
    got = {
        c.coordinate: c.value for r in wb["Summary"].iter_rows() for c in r if c.value is not None
    }
    assert got == REF[case]["cells"]
    pivot, cache, records = parts(wb)
    for tag in TAGS:
        found = re.search(rf"<{tag}[ >/].*?(?:</{tag}>|/>)", pivot, re.S)
        assert (found[0] if found else None) == REF[case]["xml"][tag], tag
    fields = re.findall(r"<pivotField(?=[ />])[^>]*?(?:/>|>.*?</pivotField>)", pivot, re.S)
    assert fields[2] == REF[case]["channel_field"]
    assert (
        re.search(r'<cacheField name="Channel".*?</cacheField>', cache, re.S)[0]
        == (REF[case]["cache_field"])
    )
    tokens = [
        re.findall(r"<[a-z]+ v=\"[^\"]*\"/>|<m/>", r)[2]
        for r in re.findall(r"<r>(.*?)</r>", records, re.S)
    ]
    assert tokens == REF[case]["channel_records"]


@pytest.mark.parametrize("case", sorted(CASES))
def test_check_calls_a_boolean_pivot_current(case, tmp_path):
    path = tmp_path / "b.xlsx"
    build(case).save(path)
    report = xlpivot.check(path)
    assert report.ok, str(report)


def test_booleans_survive_a_refresh_and_a_new_row(tmp_path):
    path = tmp_path / "b.xlsx"
    build("bool2_cols").save(path)
    wb = openpyxl.load_workbook(path)
    wb["Data"].append(["East", "Q3", True, "Cog", 10, 1])
    wb.save(path)
    assert xlpivot.refresh(path).ok and xlpivot.check(path).ok
    ws = openpyxl.load_workbook(path)["Summary"]
    assert ws["C8"].value == 1090  # East row would be 310, the TRUE column total is 1090


def test_true_false_mixed_with_other_values_is_refused():
    rows = flags()
    rows[0][2] = "Online"
    wb = workbook(rows)
    with pytest.raises(UnsupportedPivotFeature, match="mixed with other values"):
        xlpivot.add(wb["Data"], target=wb["Summary"]["A3"], name="P", rows=["Channel"], values=V1)
    rows = flags()
    rows[0][2] = 1
    with pytest.raises(UnsupportedPivotFeature, match="mixed with other values"):
        xlpivot.add(
            workbook(rows)["Data"],
            target=workbook(rows)["Summary"]["A3"],
            name="P",
            rows=["Channel"],
            values=V1,
        )


@pytest.mark.parametrize("how", ["sum", "average", "min", "max"])
def test_only_count_works_on_a_true_false_field(how):
    wb = workbook(flags())
    with pytest.raises(UnsupportedPivotFeature, match="count"):
        xlpivot.add(
            wb["Data"],
            target=wb["Summary"]["A3"],
            name="P",
            rows=["Region"],
            values={"Channel": how},
        )


def test_a_true_false_column_alone_with_all_true_or_all_false(tmp_path):
    rows = [list(r) for r in BASE]
    for r in rows:
        r[2] = True
    wb = workbook(rows)
    xlpivot.add(wb["Data"], target=wb["Summary"]["A3"], name="P", rows=["Channel"], values=V1)
    path = tmp_path / "t.xlsx"
    wb.save(path)
    assert xlpivot.check(path).ok
    assert wb["Summary"]["A4"].value == "TRUE" and wb["Summary"]["B4"].value == 1770


def test_a_blank_only_column_is_still_text_blank_not_boolean():
    rows = [list(r) for r in BASE]
    for r in rows:
        r[2] = None
    wb = workbook(rows)
    xlpivot.add(wb["Data"], target=wb["Summary"]["A3"], name="P", rows=["Channel"], values=V1)
    assert wb["Summary"]["A4"].value == "(blank)"


def test_from_dataframe_keeps_booleans_as_true_false_cells(tmp_path):
    pd = pytest.importorskip("pandas")
    frame = pd.DataFrame(
        {"Region": ["a", "b", "a", "b"], "Paid": [True, False, True, None], "V": [1, 2, 3, 4]}
    ).astype({"Paid": "boolean"})
    path = tmp_path / "f.xlsx"
    xlpivot.from_dataframe(frame, path, rows=["Paid"], values={"V": "sum"})
    data = openpyxl.load_workbook(path)["Data"]
    assert data["B2"].value is True and data["B3"].value is False and data["B5"].value is None
    assert xlpivot.check(path).ok
    ws = openpyxl.load_workbook(path)["Summary"]
    assert [ws.cell(r, 1).value for r in range(4, 8)] == ["FALSE", "TRUE", "(blank)", "Grand Total"]
    assert PivotValidationError  # imported for the neighbouring tests
