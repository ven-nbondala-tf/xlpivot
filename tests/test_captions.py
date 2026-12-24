"""Header captions replace "Row Labels" and "Column Labels" in the compact layout."""

import io
import re
import zipfile

import pytest
from helpers import workbook

import xlpivot
from xlpivot.errors import PivotValidationError


def make(**kw):
    wb = workbook()
    kw.setdefault("rows", ["Region"])
    kw.setdefault("values", {"Revenue": "sum"})
    xlpivot.add(wb["Data"], target=wb["Summary"]["A3"], name="P", **kw)
    return wb


def test_row_caption_replaces_row_labels():
    wb = make(row_header_caption="Regions")
    assert wb["Summary"]["A3"].value == "Regions"


def test_both_captions_match_excel_layout():
    # Cells and attributes as Excel wrote them for the same request.
    wb = make(columns=["Quarter"], row_header_caption="Regions", column_header_caption="Quarters")
    s = wb["Summary"]
    assert (s["A3"].value, s["B3"].value, s["A4"].value) == (
        "Sum of Revenue",
        "Quarters",
        "Regions",
    )
    buf = io.BytesIO()
    wb.save(buf)
    xml = zipfile.ZipFile(buf).read("xl/pivotTables/pivotTable1.xml").decode()
    assert 'rowHeaderCaption="Regions"' in xml and 'colHeaderCaption="Quarters"' in xml
    assert re.search(r'outline="1"', xml)


def test_default_writes_no_caption_attribute():
    buf = io.BytesIO()
    make().save(buf)
    xml = zipfile.ZipFile(buf).read("xl/pivotTables/pivotTable1.xml").decode()
    assert "HeaderCaption" not in xml


def test_check_reads_captions(tmp_path):
    wb = make(columns=["Quarter"], row_header_caption="Regions", column_header_caption="Quarters")
    path = tmp_path / "c.xlsx"
    wb.save(path)
    assert xlpivot.check(path).ok
    wb["Summary"]["A4"].value = "Zones"  # the caption cell no longer matches
    wb.save(path)
    assert not xlpivot.check(path).ok


@pytest.mark.parametrize("bad", ["", "  ", "a\x01b", "x" * 256, 5])
def test_bad_caption(bad):
    with pytest.raises(PivotValidationError):
        make(row_header_caption=bad)
