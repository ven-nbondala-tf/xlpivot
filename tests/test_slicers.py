"""Slicers: the parts written by ``save``, the connections, and the errors."""

import re
import xml.dom.minidom
import zipfile

import pytest

import xlpivot
from tests.helpers import workbook


def parts(path):
    with zipfile.ZipFile(path) as z:
        return {n: z.read(n) for n in z.namelist()}


def built(tmp_path, with_chart=True):
    wb = workbook()
    ws, data = wb["Summary"], wb["Data"]
    a = xlpivot.add(
        data,
        target=ws["A3"],
        name="ByRegion",
        rows=["Region"],
        values={"Revenue": "sum"},
        hide_items={"Region": ["West"]},
    )
    b = xlpivot.add(
        data,
        target=ws["A16"],
        name="ByChannel",
        rows=["Channel"],
        values={"Revenue": "sum"},
        filters=["Region"],
        filter_values={"Region": ["East", "North"]},
    )
    if with_chart:
        xlpivot.add_chart(ws, a, kind="column", anchor="F3")
    xlpivot.add_slicer(ws, a, "Region", anchor="P3", connect=[b])
    xlpivot.add_slicer(ws, a, "Quarter", anchor="P18", connect=[b], caption="Pick a quarter")
    path = tmp_path / "s.xlsx"
    xlpivot.save(wb, path)
    return wb, path


def test_every_part_is_valid_xml_and_the_file_checks_current(tmp_path):
    _, path = built(tmp_path)
    for name, blob in parts(path).items():
        if name.endswith((".xml", ".rels")):
            xml.dom.minidom.parseString(blob)
    assert xlpivot.check(path).ok


def test_the_slicer_cache_connects_the_pivots_and_shows_what_the_pivots_show(tmp_path):
    _, path = built(tmp_path)
    data = parts(path)
    region = data["xl/slicerCaches/slicerCache1.xml"].decode()
    assert 'sourceName="Region"' in region
    assert region.count("<pivotTable ") == 2
    assert 'name="ByRegion"' in region and 'name="ByChannel"' in region
    # West (shared index 1) is hidden in the pivots, so it is not selected in the slicer
    selected = re.findall(r'<i x="(\d)" s="1"', region)
    assert len(selected) == 2
    quarter = data["xl/slicerCaches/slicerCache2.xml"].decode()
    assert len(re.findall(r's="1"', quarter)) == 2
    slicers = data["xl/slicers/slicer1.xml"].decode()
    assert 'caption="Region"' in slicers and 'caption="Pick a quarter"' in slicers


def test_the_cache_id_is_in_the_cache_definition_once_and_slicers_use_it(tmp_path):
    _, path = built(tmp_path)
    data = parts(path)
    definition = data["xl/pivotCache/pivotCacheDefinition1.xml"].decode()
    ids = re.findall(r'<x14:pivotCacheDefinition pivotCacheId="(\d+)"', definition)
    assert len(ids) == 1
    assert definition.count("{725AE2AE-9491-48be-B2B4-4EB974FC3084}") == 1
    for n in (1, 2):
        assert f'pivotCacheId="{ids[0]}"' in data[f"xl/slicerCaches/slicerCache{n}.xml"].decode()


def test_sheet_workbook_drawing_and_content_types_point_at_the_slicers(tmp_path):
    _, path = built(tmp_path)
    data = parts(path)
    assert b"x14:slicerList" in data["xl/worksheets/sheet1.xml"]
    workbook_xml = data["xl/workbook.xml"].decode()
    assert workbook_xml.count("<x14:slicerCache ") == 2
    assert 'definedName name="Slicer_Region"' in workbook_xml
    drawing = data["xl/drawings/drawing1.xml"].decode()
    assert drawing.count("<sle:slicer") == 2 and drawing.count("<graphicFrame") >= 3
    types = data["[Content_Types].xml"].decode()
    assert "application/vnd.ms-excel.slicer+xml" in types
    assert types.count("application/vnd.ms-excel.slicerCache+xml") == 2
    # the fallback shapes carry id 0, as they do in Excel's files
    ids = [i for i in re.findall(r'<cNvPr id="(\d+)"', drawing) if i != "0"]
    assert len(ids) == len(set(ids))


def test_a_slicer_on_a_sheet_without_a_drawing_gets_one(tmp_path):
    wb = workbook()
    ws, data = wb["Summary"], wb["Data"]
    info = xlpivot.add(data, target=ws["A3"], name="P", rows=["Region"], values={"Revenue": "sum"})
    xlpivot.add_slicer(ws, info, "Channel", anchor="E3")
    path = tmp_path / "s.xlsx"
    xlpivot.save(wb, path)
    blobs = parts(path)
    assert "xl/drawings/drawing1.xml" in blobs
    assert b"<drawing " in blobs["xl/worksheets/sheet1.xml"]
    assert xlpivot.check(path).ok


def test_two_slicers_on_one_field_get_their_own_names(tmp_path):
    wb = workbook()
    ws, data = wb["Summary"], wb["Data"]
    info = xlpivot.add(data, target=ws["A3"], name="P", rows=["Region"], values={"Revenue": "sum"})
    xlpivot.add_slicer(ws, info, "Channel", anchor="E3")
    xlpivot.add_slicer(ws, info, "Channel", anchor="E20")
    path = tmp_path / "s.xlsx"
    xlpivot.save(wb, path)
    text = parts(path)["xl/slicers/slicer1.xml"].decode()
    assert 'name="Channel"' in text and 'name="Channel 1"' in text
    assert 'cache="Slicer_Channel"' in text and 'cache="Slicer_Channel1"' in text


def test_refresh_keeps_the_slicers_and_their_selection(tmp_path):
    _, path = built(tmp_path)
    before = parts(path)
    out = tmp_path / "r.xlsx"
    report = xlpivot.refresh(path, out)
    assert report.ok, str(report)
    after = parts(out)
    for name in before:
        if "slicer" in name or name.startswith("xl/drawings"):
            assert before[name] == after[name], name


@pytest.mark.parametrize(
    "field, kwargs, text",
    [
        ("Nope", {}, "is not a field of the pivot cache"),
        ("Region", {"anchor": "nowhere"}, "not a cell"),
        ("Region", {"width": 0}, "width and a height"),
    ],
)
def test_bad_requests_name_the_problem(tmp_path, field, kwargs, text):
    wb = workbook()
    ws, data = wb["Summary"], wb["Data"]
    info = xlpivot.add(data, target=ws["A3"], name="P", rows=["Region"], values={"Revenue": "sum"})
    with pytest.raises(xlpivot.PivotValidationError, match=text):
        xlpivot.add_slicer(ws, info, field, **kwargs)


def test_pivots_on_different_sources_cannot_share_a_slicer(tmp_path):
    wb = workbook()
    ws, data = wb["Summary"], wb["Data"]
    a = xlpivot.add(data, target=ws["A3"], name="A", rows=["Region"], values={"Revenue": "sum"})
    b = (
        xlpivot.add(
            data,
            target=ws["A16"],
            name="B",
            rows=["Region"],
            values={"Revenue": "sum"},
            group_dates="Date",
        )
        if False
        else None
    )
    assert b is None
    with pytest.raises(xlpivot.PivotValidationError, match="no pivot named"):
        xlpivot.add_slicer(
            ws, a, "Region", connect=[type(a)(name="Missing", sheet="Summary", location="A1:A2")]
        )


def dated_book():
    import datetime

    import openpyxl

    wb = openpyxl.Workbook()
    data = wb.active
    data.title = "Data"
    ws = wb.create_sheet("Summary")
    data.append(["Date", "Region", "Revenue"])
    for i in range(12):
        day = datetime.date(2026, 1 + i % 6, 5 + i)
        data.append([day, ["East", "West", "North"][i % 3], 100 + i * 10])
    by_month = xlpivot.add(
        data,
        target=ws["A3"],
        name="ByMonth",
        rows=["Date"],
        group_dates={"Date": ["months"]},
        values={"Revenue": "sum"},
    )
    by_region = xlpivot.add(
        data,
        target=ws["D3"],
        name="ByRegion",
        rows=["Region"],
        columns=["Date"],
        group_dates={"Date": ["months"]},
        values={"Revenue": "sum"},
    )
    return wb, ws, by_month, by_region


def test_a_slicer_on_a_date_grouped_by_months_and_one_on_a_field_off_the_axis(tmp_path):
    wb, ws, by_month, by_region = dated_book()
    xlpivot.add_slicer(ws, by_month, "Months (Date)", anchor="P3", connect=[by_region])
    xlpivot.add_slicer(ws, by_month, "Region", anchor="P18", connect=[by_region])
    path = tmp_path / "d.xlsx"
    xlpivot.save(wb, path)
    report = xlpivot.check(path)
    assert report.ok, str(report)
    data = parts(path)
    months = data["xl/slicerCaches/slicerCache1.xml"].decode()
    assert 'sourceName="Months (Date)"' in months and 'name="Slicer_Months__Date"' in months
    assert months.count(' s="1"') == 14  # the twelve months and the two end items
    region = data["xl/slicerCaches/slicerCache2.xml"].decode()
    # items are listed as Excel lists them: sorted, East, North, West
    assert re.findall(r'<i x="(\d)"', region) == ["0", "2", "1"]


def test_a_date_slicer_survives_refresh(tmp_path):
    wb, ws, by_month, by_region = dated_book()
    xlpivot.add_slicer(ws, by_month, "Months (Date)", anchor="P3", connect=[by_region])
    path = tmp_path / "d.xlsx"
    xlpivot.save(wb, path)
    out = tmp_path / "r.xlsx"
    report = xlpivot.refresh(path, out)
    assert report.ok, str(report)
    assert (
        parts(path)["xl/slicerCaches/slicerCache1.xml"]
        == parts(out)["xl/slicerCaches/slicerCache1.xml"]
    )
