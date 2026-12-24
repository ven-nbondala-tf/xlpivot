"""The XML xlpivot writes is compared with what Excel itself wrote for the same pivot."""

import datetime as dt
import io
import json
import pathlib
import zipfile

import openpyxl
import pytest
from helpers import BASE, HEAD, as_table, blanks, mixed_codes, normal, workbook

import xlpivot

GOLDEN = pathlib.Path(__file__).parent / "golden"
VALUES = {"Revenue": "sum"}

CASES = {
    "01": ({}, [dict(rows=["Region"], values=VALUES)]),
    "02": ({}, [dict(rows=["Region"], columns=["Quarter"], values=VALUES)]),
    "03": ({}, [dict(rows=["Region"], values={"Revenue": "sum", "Units": "sum"})]),
    "04": ({}, [dict(rows=["Region"], values=VALUES, filters=["Channel"])]),
    "05": ({"rows": blanks()}, [dict(rows=["Region"], values=VALUES)]),
    "06": ({"rows": mixed_codes()}, [dict(rows=["Code"], values=VALUES)]),
    "08": ({"table": True}, [dict(rows=["Region"], values=VALUES)]),
    "09": ({}, [dict(rows=["Region", "Product"], values=VALUES)]),
    "10": ({}, [dict(rows=["Region", "Product"], values=VALUES, subtotals=False)]),
    "11": ({}, [dict(rows=["Region"], columns=["Quarter", "Channel"], values=VALUES)]),
    "12": ({"dates": True}, [dict(rows=["Date"], values=VALUES)]),
    "13": (
        {"target": "A4"},
        [dict(rows=["Region"], values=VALUES, filters=["Product", "Channel"])],
    ),
    "14": (
        {},
        [dict(rows=["Region"], columns=["Quarter"], values={"Revenue": "sum", "Units": "sum"})],
    ),
}

# Cases made by reconfiguring an Excel-made pivot through AppleScript. The cache of such a file
# still holds items for fields that were on an axis earlier, so only the pivot definition is
# compared, and from it only what the option controls (see ``shape``).
PARTIAL = {
    "20": (
        {},
        [
            dict(
                rows=["Region"],
                columns=["Quarter"],
                values=VALUES,
                row_header_caption="Regions",
                column_header_caption="Quarters",
            )
        ],
    ),
    "21": ({}, [dict(rows=["Region"], values={"Revenue": ("sum", "#,##0.00")})]),
    "22": ({}, [dict(rows=["Region"], values={"Revenue": ("sum", "currency")})]),
}


def shape(xml: str) -> str:
    """The pivot definition without the items of fields that are not on an axis."""
    import re

    def drop(m: "re.Match[str]") -> str:
        field = m.group(0)
        return (
            field if " axis=" in field.split(">", 1)[0] else re.sub(r"<items.*?</items>", "", field)
        )

    out = re.sub(r"<pivotField [^>]*?(?:/>|>.*?</pivotField>)", drop, xml)
    out = re.sub(r"(<pivotField [^>]*?)></pivotField>", r"\1/>", out)
    return re.sub(r' createdVersion="\d+"', "", out, count=1)


def build_bytes(case: str) -> bytes:
    opts, pivots = CASES[case]
    head = None
    if case == "06":
        head = ["Code", "Quarter", "Channel", "Product", "Revenue", "Units"]
    rows = opts.get("rows")
    if opts.get("dates"):
        head = [*HEAD, "Date"]
        rows = [[*r, dt.datetime(2024, 1, 1) + dt.timedelta(days=i)] for i, r in enumerate(BASE)]
    wb = workbook(rows, head)
    if opts.get("dates"):
        for cell in wb["Data"]["G"][1:]:
            cell.number_format = "yyyy\\-mm\\-dd"
    source = wb["Data"]
    if opts.get("table"):
        as_table(wb)
        source = "SalesTable"
    for spec in pivots:
        xlpivot.add(
            source, target=wb["Summary"][opts.get("target", "A3")], name="PivotTable1", **spec
        )
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def build(case: str) -> zipfile.ZipFile:
    return zipfile.ZipFile(io.BytesIO(build_bytes(case)))


@pytest.mark.parametrize("case", sorted(CASES))
@pytest.mark.parametrize(
    "part", ["pivotTable1.xml", "pivotCacheDefinition1.xml", "pivotCacheRecords1.xml"]
)
def test_matches_excel(case, part):
    z = build(case)
    folder = "xl/pivotTables/" if part.startswith("pivotTable") else "xl/pivotCache/"
    want = (GOLDEN / case / part).read_text().strip()
    assert normal(z.read(folder + part)) == want


@pytest.mark.parametrize("part", ["pivotTable1.xml", "pivotTable2.xml"])
def test_two_pivots_share_one_cache(part):
    wb = workbook()
    ws = wb["Summary"]
    # Excel wrote the pivot at E3 first in this reference file.
    xlpivot.add(
        wb["Data"], target=ws["E3"], rows=["Quarter"], values={"Units": "sum"}, name="PivotTable2"
    )
    xlpivot.add(wb["Data"], target=ws["A3"], rows=["Region"], values=VALUES, name="PivotTable1")
    buf = io.BytesIO()
    wb.save(buf)
    z = zipfile.ZipFile(buf)
    names = z.namelist()
    assert sum(n.startswith("xl/pivotCache/pivotCacheDefinition") for n in names) == 1
    assert sum(n.startswith("xl/pivotCache/pivotCacheRecords") for n in names) == 1
    assert normal(z.read("xl/pivotTables/" + part)) == (GOLDEN / "07" / part).read_text().strip()
    for part_name in ("pivotCacheDefinition1.xml", "pivotCacheRecords1.xml"):
        assert (
            normal(z.read("xl/pivotCache/" + part_name))
            == (GOLDEN / "07" / part_name).read_text().strip()
        )
    workbook_xml = z.read("xl/workbook.xml").decode()
    assert workbook_xml.count("<pivotCache ") == 1


def test_package_wiring():
    z = build("02")
    types = z.read("[Content_Types].xml").decode()
    for part in (
        "pivotTables/pivotTable1",
        "pivotCache/pivotCacheDefinition1",
        "pivotCache/pivotCacheRecords1",
    ):
        assert f'PartName="/xl/{part}.xml"' in types
    assert (
        "../pivotCache/pivotCacheDefinition1.xml"
        in z.read("xl/pivotTables/_rels/pivotTable1.xml.rels").decode()
    )
    assert (
        "pivotCacheRecords1.xml"
        in z.read("xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels").decode()
    )
    sheet_rels = [n for n in z.namelist() if n.startswith("xl/worksheets/_rels/")]
    assert any("pivotTable1.xml" in z.read(n).decode() for n in sheet_rels)


@pytest.mark.parametrize("case", ["09", "10", "11", "12", "13", "14"])
def test_cells_match_what_excel_calculated(case):
    """The numbers and labels in the cells equal the ones in the file Excel saved."""
    ws = openpyxl.load_workbook(io.BytesIO(build_bytes(case)))["Summary"]
    want = json.loads((GOLDEN / case / "cells.json").read_text())
    for r, row in enumerate(want):
        for c, expected in enumerate(row):
            actual = ws.cell(1 + r, 1 + c).value
            if isinstance(actual, dt.datetime):
                actual = actual.isoformat()
            if expected is None:
                assert actual is None, (case, r, c)
            else:
                assert actual == expected, (case, r, c)


def test_version_numbers_are_the_ones_excel_writes_for_a_pivot_made_from_the_menus():
    """A pivot built through Insert > PivotTable in Excel 16.110.2 has createdVersion 8.

    The macro-built references had 5. Everything else in the two files was identical.
    """
    z = build("01")
    for part in ("xl/pivotTables/pivotTable1.xml", "xl/pivotCache/pivotCacheDefinition1.xml"):
        text = z.read(part).decode()
        assert 'createdVersion="8"' in text
        assert 'refreshedVersion="8"' in text or 'updatedVersion="8"' in text
        assert 'minRefreshableVersion="3"' in text


@pytest.mark.parametrize("case", sorted(PARTIAL))
def test_matches_excel_definition(case):
    CASES[case] = PARTIAL[case]
    try:
        z = build(case)
    finally:
        del CASES[case]
    want = (GOLDEN / case / "pivotTable1.xml").read_text().strip()
    got = normal(z.read("xl/pivotTables/pivotTable1.xml"))
    assert shape(got) == shape(want)
