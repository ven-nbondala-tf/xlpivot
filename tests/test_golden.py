"""The XML xlpivot writes is compared with what Excel itself wrote for the same pivot."""

import io
import pathlib
import zipfile

import pytest
from helpers import as_table, blanks, mixed_codes, normal, workbook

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
}


def build(case: str) -> zipfile.ZipFile:
    opts, pivots = CASES[case]
    head = None
    if case == "06":
        head = ["Code", "Quarter", "Channel", "Product", "Revenue", "Units"]
    wb = workbook(opts.get("rows"), head)
    source = wb["Data"]
    if opts.get("table"):
        as_table(wb)
        source = "SalesTable"
    for spec in pivots:
        xlpivot.add(source, target=wb["Summary"]["A3"], name="PivotTable1", **spec)
    buf = io.BytesIO()
    wb.save(buf)
    return zipfile.ZipFile(buf)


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
