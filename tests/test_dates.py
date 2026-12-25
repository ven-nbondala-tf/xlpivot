"""A date field as a row, column or filter field, compared with pivots Excel for Mac built.

For each case Excel built the pivot over the usual test data plus a Date column (a different day
for each row), with some dates repeated, cleared or given a time of day. The cell values, number
formats and alignment, the pivot definition, the axis fields, and the Date cache field and
records must equal what xlpivot writes.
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

REF = json.loads((pathlib.Path(__file__).parent / "golden/dates/excel_dates.json").read_text())
V1 = {"Revenue": "sum"}
DUPES = "dupes"
CASES = {
    "d01_col": (None, dict(rows=["Region"], columns=["Date"])),
    "d02_filter": (None, dict(rows=["Region"], filters=["Date"])),
    "d03_row2_date": (None, dict(rows=["Region", "Date"])),
    "d04_row1_date_then": (None, dict(rows=["Date", "Region"])),
    "d05_dupes_col": (DUPES, dict(rows=["Region"], columns=["Date"])),
    "d06_dupes_row": (DUPES, dict(rows=["Date"])),
    "d07_blank_row": ("blank", dict(rows=["Date"])),
    "d08_times_row": ("times", dict(rows=["Date"])),
    "d09_blank_col": ("blank", dict(rows=["Region"], columns=["Date"])),
    "d10_two_filters": (None, dict(rows=["Region"], filters=["Channel", "Date"])),
    "d11_row_date_col_q": (None, dict(rows=["Date"], columns=["Quarter"])),
    "d12_times_col": ("times", dict(rows=["Region"], columns=["Date"])),
    "d13_blank_row2": ("blank", dict(rows=["Region", "Date"])),
    "d14_row_date_two_v": (None, dict(rows=["Date"], values={"Revenue": "sum", "Units": "sum"})),
    "d15_filter_dupes": (DUPES, dict(rows=["Region"], filters=["Date"])),
}
TAGS = ("location", "rowFields", "rowItems", "colFields", "colItems", "pageFields", "dataFields")
FIELD = r"<pivotField(?=[ />])[^>]*?(?:/>|>.*?</pivotField>)"


def source(change):
    day0 = dt.datetime(2024, 1, 1)
    days = [day0 + dt.timedelta(days=i) for i in range(len(BASE))]
    if change == DUPES:
        days[1], days[2], days[4] = days[0], days[0], days[3]
    elif change == "blank":
        days[2] = None
    elif change == "times":
        days[1] += dt.timedelta(hours=12)
        days[3] += dt.timedelta(hours=1)
    rows = [[*r, d] for r, d in zip(BASE, days, strict=True)]
    wb = workbook(rows, [*HEAD, "Date"])
    for cell in wb["Data"]["G"][1:]:
        cell.number_format = "yyyy\\-mm\\-dd"
    return wb


def build(case):
    change, options = CASES[case]
    wb = source(change)
    options = {"values": V1, **options}
    start = "A4" if len(options.get("filters", [])) == 2 else "A3"
    xlpivot.add(wb["Data"], target=wb["Summary"][start], name="PivotTable1", **options)
    return wb


def shown(value):
    return value.isoformat() if isinstance(value, dt.datetime) else value


@pytest.mark.parametrize("case", sorted(CASES))
def test_dates_match_excel(case):
    wb = build(case)
    got = {
        c.coordinate: [shown(c.value), c.number_format, c.alignment.horizontal, c.alignment.indent]
        for r in wb["Summary"].iter_rows()
        for c in r
        if c.value is not None
    }
    want = REF[case]["cells"]
    # Excel leaves the number format of a filter's "(All)" and of a label alone, so compare
    # the number format only where the value is a date.
    for key, (value, fmt, horizontal, indent) in want.items():
        g = got[key]
        assert g[0] == value, key
        if isinstance(value, str) and re.match(r"\d{4}-\d\d-\d\dT", value):
            assert g[1:] == [fmt, horizontal, indent], key
    assert got.keys() == want.keys()
    buf = io.BytesIO()
    wb.save(buf)
    z = zipfile.ZipFile(buf)
    xml = z.read("xl/pivotTables/pivotTable1.xml").decode()
    for tag in TAGS:
        found = re.search(rf"<{tag}[ >/].*?(?:</{tag}>|/>)", xml, re.S)
        assert (found[0] if found else None) == REF[case]["xml"][tag], tag
    axis = [f for f in re.findall(FIELD, xml, re.S) if "axis=" in f.split(">")[0]]
    assert [normal(f) for f in axis] == [normal(f) for f in REF[case]["axis_fields"]]
    names = z.namelist()
    cache = z.read(next(n for n in names if re.search(r"pivotCacheDefinition\d+\.xml$", n)))
    records = z.read(next(n for n in names if re.search(r"pivotCacheRecords\d+\.xml$", n)))
    field = re.search(r'<cacheField name="Date".*?</cacheField>', cache.decode(), re.S)[0]
    assert normal(field) == normal(REF[case]["cache_field"])
    tokens = [
        re.findall(r"<[a-z]+ v=\"[^\"]*\"/>|<m/>", r)[6]
        for r in re.findall(r"<r>(.*?)</r>", records.decode(), re.S)
    ]
    assert tokens == REF[case]["records"]


@pytest.mark.parametrize("case", sorted(CASES))
def test_a_date_pivot_is_current_and_survives_refresh_and_resave(case, tmp_path):
    path = tmp_path / "d.xlsx"
    build(case).save(path)
    assert xlpivot.check(path).ok, str(xlpivot.check(path))
    before = [[c.value for c in r] for r in openpyxl.load_workbook(path)["Summary"].iter_rows()]
    assert xlpivot.refresh(path).ok
    after = [[c.value for c in r] for r in openpyxl.load_workbook(path)["Summary"].iter_rows()]
    assert before == after
    resaved = tmp_path / "o.xlsx"
    openpyxl.load_workbook(path).save(resaved)
    assert xlpivot.check(resaved).ok


FORMATS = json.loads(
    (pathlib.Path(__file__).parent / "golden/dates/excel_date_formats.json").read_text()
)
DAYS = [
    dt.datetime(2024, 1, 1),
    dt.datetime(2024, 1, 2, 12),
    dt.datetime(2024, 1, 3),
    dt.datetime(2024, 1, 4, 1),
]


@pytest.mark.parametrize("fmt", sorted(FORMATS))
def test_date_text_matches_excel_subtotal_titles(fmt):
    from xlpivot.dates import format_date

    assert [format_date(d, fmt) for d in DAYS] == FORMATS[fmt]


def test_an_elapsed_time_format_is_refused():
    from xlpivot.dates import format_date
    from xlpivot.errors import UnsupportedPivotFeature

    with pytest.raises(UnsupportedPivotFeature, match="elapsed"):
        format_date(DAYS[0], "[h]:mm")
