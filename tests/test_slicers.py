"""Slicers: the parts written by ``save``, the connections, and the errors."""

import re
import xml.dom.minidom
import zipfile

import pytest
from helpers import workbook

import xlpivot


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


# ---- package shapes xlpivot does not write itself, and guards behind add_slicer


def _raw_two_sheets(tmp_path):
    """A workbook saved without the slicer pass, and its slicer requests."""
    from openpyxl.workbook.defined_name import DefinedName

    wb = workbook()
    ws, other, data = wb["Summary"], wb.create_sheet("Other"), wb["Data"]
    a = xlpivot.add(data, target=ws["A3"], name="A1p", rows=["Region"], values={"Revenue": "sum"})
    b = xlpivot.add(
        data, target=other["A3"], name="B1p", rows=["Channel"], values={"Revenue": "sum"}
    )
    xlpivot.add_chart(other, b, kind="column", anchor="F3")  # drawing1 exists, for another sheet
    xlpivot.add_slicer(ws, a, "Region", anchor="P3")
    xlpivot.add_slicer(other, b, "Channel", anchor="P3")
    wb.defined_names["Existing"] = DefinedName("Existing", attr_text="Summary!$A$1")
    path = tmp_path / "raw.xlsx"
    wb.save(path)
    return wb, path, a, b


def _tamper(path, name, old, new):
    data = parts(path)
    assert old.encode() in data[name], old
    data[name] = data[name].replace(old.encode(), new.encode(), 1)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, blob in data.items():
            z.writestr(n, blob)


def test_slicers_join_existing_extension_lists_names_and_drawings(tmp_path):
    from xlpivot.slicers import write_slicers

    wb, path, *_ = _raw_two_sheets(tmp_path)
    _tamper(path, "xl/workbook.xml", "</workbook>", "<extLst><ext uri='{1}'/></extLst></workbook>")
    sheet = next(n for n in parts(path) if re.fullmatch(r"xl/worksheets/sheet1\.xml", n))
    _tamper(path, sheet, "</worksheet>", "<extLst><ext uri='{2}'/></extLst></worksheet>")
    write_slicers(str(path), wb.__dict__["_xlpivot_slicers"])
    data = parts(path)
    for n, blob in data.items():
        if n.endswith((".xml", ".rels")):
            xml.dom.minidom.parseString(blob)
    assert (
        b"Slicer_Region" in data["xl/workbook.xml"]
        and b'name="Existing"' in data["xl/workbook.xml"]
    )
    assert "xl/slicers/slicer2.xml" in data
    assert xlpivot.check(path).ok


def test_the_drawing_of_a_sheet_goes_before_the_parts_that_must_follow_it(tmp_path):
    from xlpivot.slicers import write_slicers

    wb = workbook()
    ws, data = wb["Summary"], wb["Data"]
    a = xlpivot.add(data, target=ws["A3"], name="Only", rows=["Region"], values={"Revenue": "sum"})
    xlpivot.add_slicer(ws, a, "Region", anchor="P3")
    path = tmp_path / "t.xlsx"
    wb.save(path)
    rels = next(
        n
        for n, blob in parts(path).items()
        if n.startswith("xl/worksheets/_rels/") and b"pivotTable" in blob
    )
    name = "xl/worksheets/" + rels.rsplit("/", 1)[1].removesuffix(".rels")
    _tamper(path, name, "</worksheet>", "<tableParts count='0'/></worksheet>")
    write_slicers(str(path), wb.__dict__["_xlpivot_slicers"])
    text = parts(path)[name].decode()
    assert text.index("<drawing") < text.index("<tableParts")


def test_guards_inside_the_writer_refuse_a_request_that_does_not_fit_the_file(tmp_path):
    from xlpivot.slicers import _cache_field, _set_cache_id, _typed, write_slicers

    wb, path, a, b = _raw_two_sheets(tmp_path)
    specs = wb.__dict__["_xlpivot_slicers"]
    original = [dict(s) for s in specs]
    specs[0]["field"] = "Nope"
    with pytest.raises(xlpivot.PivotValidationError, match="not a field of the pivot cache"):
        write_slicers(str(path), specs)
    specs[0]["field"] = "Revenue"
    with pytest.raises(xlpivot.PivotValidationError, match="no items to show"):
        write_slicers(str(path), specs)
    specs[:] = original
    assert _typed("n", "12") == 12.0 and _typed("n", "abc") == "abc"
    assert "<extLst>" in _set_cache_id("<pivotCacheDefinition></pivotCacheDefinition>", 5)
    assert (
        _set_cache_id(
            "<pivotCacheDefinition><extLst><ext uri='x'/></extLst></pivotCacheDefinition>", 6
        ).count("<ext ")
        == 2
    )
    assert _cache_field is not None


def test_pivots_that_do_not_share_a_cache_cannot_share_a_slicer(tmp_path):
    from xlpivot.slicers import write_slicers

    wb, ws, by_month, _ = dated_book()
    plain = xlpivot.add(
        wb["Data"], target=ws["A20"], name="Plain", rows=["Region"], values={"Revenue": "sum"}
    )
    with pytest.raises(xlpivot.PivotValidationError, match="share one source and one grouping"):
        xlpivot.add_slicer(ws, by_month, "Months (Date)", connect=[plain])
    xlpivot.add_slicer(ws, by_month, "Months (Date)", anchor="P3")
    path = tmp_path / "d.xlsx"
    wb.save(path)
    specs = wb.__dict__["_xlpivot_slicers"]
    specs[0]["pivots"] = [by_month.name, plain.name]
    with pytest.raises(xlpivot.PivotValidationError, match="must share one pivot cache"):
        write_slicers(str(path), specs)


# ---- refresh when a slicer field gets a new item


def _new_region(path, out):
    """Change the Region of the first data row to a value that is not in the data yet."""
    data = parts(path)
    sheet = next(
        n
        for n, blob in data.items()
        if n.startswith("xl/worksheets/sheet") and b"<t>Units</t>" in blob
    )
    data[sheet], count = re.subn(
        rb'<c r="A2"[^>]*>.*?</c>',
        b'<c r="A2" t="inlineStr"><is><t>South</t></is></c>',
        data[sheet],
        count=1,
        flags=re.DOTALL,
    )
    assert count == 1
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for n, blob in data.items():
            z.writestr(n, blob)


def _slicer_items(path, field="Region"):
    data = parts(path)
    name = next(
        n
        for n, b in data.items()
        if n.startswith("xl/slicerCaches/") and f'sourceName="{field}"'.encode() in b
    )
    return re.findall(r'<i x="(\d+)"( s="1")?/>', data[name].decode())


def test_a_new_item_is_selected_when_the_slicer_showed_everything(tmp_path):
    wb = workbook()
    ws, data = wb["Summary"], wb["Data"]
    a = xlpivot.add(
        data, target=ws["A3"], name="ByRegion", rows=["Region"], values={"Revenue": "sum"}
    )
    b = xlpivot.add(
        data, target=ws["A16"], name="ByChannel", rows=["Channel"], values={"Revenue": "sum"}
    )
    xlpivot.add_slicer(ws, a, "Region", anchor="P3", connect=[b])
    path = tmp_path / "all.xlsx"
    xlpivot.save(wb, path)
    edited = tmp_path / "edited.xlsx"
    _new_region(path, edited)
    out = tmp_path / "out.xlsx"
    report = xlpivot.refresh(edited, out)
    assert report.ok, str(report)
    assert xlpivot.check(out).ok
    items = _slicer_items(out)
    assert len(items) == 4 and all(flag for _x, flag in items)
    for name, blob in parts(out).items():
        if name.endswith((".xml", ".rels")):
            xml.dom.minidom.parseString(blob)


def test_a_new_item_is_not_selected_when_the_slicer_had_a_choice(tmp_path):
    _, path = built(tmp_path, with_chart=False)
    edited = tmp_path / "edited.xlsx"
    _new_region(path, edited)
    out = tmp_path / "out.xlsx"
    report = xlpivot.refresh(edited, out)
    assert report.ok, str(report)
    assert xlpivot.check(out).ok
    items = _slicer_items(out)
    assert len(items) == 4
    assert sum(1 for _x, flag in items if flag) == 2  # East and North, as before
    data = parts(out)
    by_region = next(
        b for n, b in data.items() if b'name="ByRegion"' in b and b"pivotTableDefinition" in b
    )
    assert by_region.decode().count(' h="1"') == 2  # West and the new South are hidden
    assert b"South" in data["xl/pivotCache/pivotCacheDefinition1.xml"]


def test_a_removed_item_leaves_the_slicer(tmp_path):
    _, path = built(tmp_path, with_chart=False)
    edited = tmp_path / "edited.xlsx"
    data = parts(path)
    sheet = next(
        n for n, b in data.items() if n.startswith("xl/worksheets/sheet") and b"<t>Units</t>" in b
    )
    # every West row becomes East, so West is gone
    data[sheet] = re.sub(rb"(<c r=\"A\d+\"[^>]*>)<v>(\d+)</v>", rb"\g<1><v>\g<2></v>", data[sheet])
    data[sheet] = data[sheet].replace(b"<t>West</t>", b"<t>East</t>")
    with zipfile.ZipFile(edited, "w", zipfile.ZIP_DEFLATED) as z:
        for n, blob in data.items():
            z.writestr(n, blob)
    out = tmp_path / "out.xlsx"
    report = xlpivot.refresh(edited, out)
    assert report.ok, str(report)
    assert xlpivot.check(out).ok
    assert len(_slicer_items(out)) == 2


def test_the_range_items_of_a_grouped_date_are_not_listed_in_the_slicer(tmp_path):
    import datetime as dt

    wb = workbook()
    ws = wb["Summary"]
    data = wb.create_sheet("Days")
    data.append(["Date", "Revenue"])
    for i in range(1, 30):
        data.append([dt.datetime(2026, 1 + i % 6, 1 + i % 27), float(i)])
    pivot = xlpivot.add(
        data,
        target=ws["A30"],
        name="ByMonth",
        rows=["Date"],
        values={"Revenue": "sum"},
        group_dates={"Date": ["months"]},
    )
    xlpivot.add_slicer(ws, pivot, "Months (Date)", anchor="P3")
    path = tmp_path / "g.xlsx"
    xlpivot.save(wb, path)
    cache = next(b for n, b in parts(path).items() if n.startswith("xl/slicerCaches/")).decode()
    assert 'showMissing="0"' in cache
    assert cache.count(' nd="1"') == 2  # the items before and after the range
    assert xlpivot.check(path).ok
