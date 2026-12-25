"""Values on rows with several row fields and with column fields, compared with Excel for Mac."""

import io
import json
import pathlib
import re
import zipfile

import openpyxl
import pytest
from helpers import workbook

import xlpivot
from xlpivot import UnsupportedPivotFeature

REF = json.loads((pathlib.Path(__file__).parent / "golden/values_on_rows.json").read_text())
V2 = {"Revenue": "sum", "Units": "sum"}
NOGRAND = dict(grand_total_row=False, grand_total_column=False)
CASES = {
    "v01_r2v2": dict(rows=["Region", "Product"]),
    "v03_r3v2": dict(rows=["Region", "Quarter", "Product"]),
    "v04_r1c1v2": dict(rows=["Region"], columns=["Quarter"]),
    "v05_r2c1v2": dict(rows=["Region", "Product"], columns=["Quarter"]),
    "v06_r1c2v2": dict(rows=["Region"], columns=["Quarter", "Channel"]),
    "v08_r2v2_nogrand": dict(rows=["Region", "Product"], **NOGRAND),
    "v09_r2c1v2_nogrand": dict(rows=["Region", "Product"], columns=["Quarter"], **NOGRAND),
}


def build(**options):
    wb = workbook()
    xlpivot.add(
        wb["Data"], target=wb["Summary"]["A3"], name="PivotTable1", values=V2,
        values_on_rows=True, **options,
    )  # fmt: skip
    return wb


@pytest.mark.parametrize("case", sorted(CASES))
def test_matches_excel(case):
    wb = build(**CASES[case])
    got = {
        c.coordinate: c.value for r in wb["Summary"].iter_rows() for c in r if c.value is not None
    }
    assert got == REF[case]["cells"]
    buf = io.BytesIO()
    wb.save(buf)
    xml = zipfile.ZipFile(buf).read("xl/pivotTables/pivotTable1.xml").decode()
    assert 'dataOnRows="1"' in xml
    for tag, want in REF[case]["xml"].items():
        if tag == "dataFields":
            continue
        pattern = r"<location[^>]*/>" if tag == "location" else rf"<{tag}[ >].*?</{tag}>"
        found = re.search(pattern, xml, re.S)
        assert (found[0] if found else None) == want, tag


@pytest.mark.parametrize("case", sorted(CASES))
def test_current_and_survives_refresh_and_resave(case, tmp_path):
    path = tmp_path / "v.xlsx"
    build(**CASES[case]).save(path)
    assert xlpivot.check(path).ok, str(xlpivot.check(path))
    before = [[c.value for c in r] for r in openpyxl.load_workbook(path)["Summary"].iter_rows()]
    assert xlpivot.refresh(path).ok
    after = [[c.value for c in r] for r in openpyxl.load_workbook(path)["Summary"].iter_rows()]
    assert before == after


def test_one_value_field_is_still_refused():
    wb = workbook()
    with pytest.raises(UnsupportedPivotFeature):
        xlpivot.add(
            wb["Data"], target=wb["Summary"]["A3"], name="P", rows=["Region", "Product"],
            values={"Revenue": "sum"}, values_on_rows=True,
        )  # fmt: skip
