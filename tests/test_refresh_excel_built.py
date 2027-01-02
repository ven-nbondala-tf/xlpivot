"""A workbook saved by Excel for Mac (pivot chart, conditional format, formula) refreshes in place.

tests/golden/refresh/excel-built-chart-cf.xlsx was made by xlpivot, opened in Excel for Mac, given a
chart over the first pivot with AppleScript, and saved by Excel. Excel rewrote every part.
"""

import pathlib
import re
import zipfile

import pytest

import xlpivot

FIXTURE = pathlib.Path(__file__).parent / "golden" / "refresh" / "excel-built-chart-cf.xlsx"
NEW_ROW = (
    '<row r="14"><c r="A14" t="inlineStr"><is><t>Asia</t></is></c>'
    '<c r="B14" t="inlineStr"><is><t>Q1</t></is></c>'
    '<c r="C14" t="inlineStr"><is><t>Online</t></is></c>'
    '<c r="D14" t="inlineStr"><is><t>Widget</t></is></c>'
    '<c r="E14"><v>77</v></c><c r="F14"><v>7</v></c></row>'
)


def parts(path):
    with zipfile.ZipFile(path) as z:
        return {n: z.read(n) for n in z.namelist()}


def edited(tmp_path):
    """The fixture with a changed number and a new region in the source, nothing else touched."""
    data = parts(FIXTURE)
    sheet = data["xl/worksheets/sheet2.xml"].decode()
    assert '<c r="E2"><v>100</v></c>' in sheet
    sheet = sheet.replace('<c r="E2"><v>100</v></c>', '<c r="E2"><v>999</v></c>')
    data["xl/worksheets/sheet2.xml"] = sheet.replace(
        "</sheetData>", NEW_ROW + "</sheetData>"
    ).encode()
    path = tmp_path / "edited.xlsx"
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, blob in data.items():
            z.writestr(name, blob)
    return path


def test_the_fixture_is_what_excel_wrote():
    data = parts(FIXTURE)
    assert b"<c:pivotSource>" in data["xl/charts/chart1.xml"]
    assert b"<conditionalFormatting" in data["xl/worksheets/sheet1.xml"]
    assert b"<f>" in data["xl/worksheets/sheet1.xml"]
    assert xlpivot.check(FIXTURE).ok


def test_every_part_but_the_pivot_parts_and_the_pivot_sheet_is_identical(tmp_path):
    path = edited(tmp_path)
    assert not xlpivot.check(path).ok  # the source grew and a number changed
    out = tmp_path / "out.xlsx"
    report = xlpivot.refresh(path, out)
    assert report.ok, str(report)
    before, after = parts(path), parts(out)
    assert list(before) == list(after)
    changed = {n for n in before if before[n] != after[n]}
    assert changed
    allowed = lambda n: n.startswith("xl/pivot") or n == "xl/worksheets/sheet1.xml"  # noqa: E731
    assert all(allowed(n) for n in changed), sorted(changed)
    for kept in ("xl/charts/chart1.xml", "xl/drawings/drawing1.xml", "xl/styles.xml",
                 "xl/sharedStrings.xml", "xl/workbook.xml", "[Content_Types].xml",
                 "xl/worksheets/sheet2.xml"):  # fmt: skip
        assert before[kept] == after[kept], kept
    assert xlpivot.check(out).ok


def test_the_conditional_format_and_the_formula_stay_as_text(tmp_path):
    path = edited(tmp_path)
    out = tmp_path / "out.xlsx"
    xlpivot.refresh(path, out)
    old = parts(path)["xl/worksheets/sheet1.xml"].decode()
    new = parts(out)["xl/worksheets/sheet1.xml"].decode()
    for pattern in (r"<conditionalFormatting.*?</conditionalFormatting>", r"<c r=\"H2\".*?</c>"):
        assert re.search(pattern, old, re.S).group(0) == re.search(pattern, new, re.S).group(0)


def test_a_pivot_chart_keeps_working_when_a_new_series_item_appears(tmp_path):
    """A new quarter is a new chart series: the charted pivot and its neighbour are left alone."""
    data = parts(FIXTURE)
    sheet = data["xl/worksheets/sheet2.xml"].decode()
    sheet = sheet.replace("</sheetData>", NEW_ROW.replace("Q1", "Q9") + "</sheetData>")
    data["xl/worksheets/sheet2.xml"] = sheet.encode()
    path = tmp_path / "newquarter.xlsx"
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, blob in data.items():
            z.writestr(name, blob)
    before = parts(path)
    out = tmp_path / "out.xlsx"
    report = xlpivot.refresh(path, out)
    by_name = {p.name: p for p in report.pivots}
    assert not report.ok
    assert "chart formats would no longer match" in " ".join(by_name["ByRegion"].notes)
    assert "shares the cache" in " ".join(by_name["ByProduct"].notes)
    assert parts(out) == before  # not one part changed


@pytest.mark.parametrize("name", ["xl/charts/chart1.xml"])
def test_the_chart_still_points_at_its_pivot(tmp_path, name):
    out = tmp_path / "out.xlsx"
    xlpivot.refresh(edited(tmp_path), out)
    assert re.search(rb"<c:pivotSource><c:name>\[[^\]]+\]Summary!\w+</c:name>", parts(out)[name])


SLICER = pathlib.Path(__file__).parent / "golden" / "refresh" / "excel-slicer-chart-cf.xlsx"


def slicer_edited(tmp_path, new_region):
    """The slicer workbook (slicer on Region, made in Excel) with its source changed."""
    data = parts(SLICER)
    sheet = data["xl/worksheets/sheet2.xml"].decode()
    sheet = sheet.replace('<c r="E2"><v>100</v></c>', '<c r="E2"><v>999</v></c>')
    if new_region:
        sheet = sheet.replace("</sheetData>", NEW_ROW + "</sheetData>")
    data["xl/worksheets/sheet2.xml"] = sheet.encode()
    path = tmp_path / ("region.xlsx" if new_region else "numbers.xlsx")
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, blob in data.items():
            z.writestr(name, blob)
    return path


def test_the_slicer_fixture_is_what_excel_wrote():
    data = parts(SLICER)
    assert b'sourceName="Region"' in data["xl/slicerCaches/slicerCache1.xml"]
    assert b'pivotCacheId="2140868057"' in data["xl/pivotCache/pivotCacheDefinition1.xml"]
    assert xlpivot.check(SLICER).ok


def test_a_slicer_stays_connected_when_only_numbers_change(tmp_path):
    path = slicer_edited(tmp_path, new_region=False)
    out = tmp_path / "out.xlsx"
    report = xlpivot.refresh(path, out)
    assert report.ok, str(report)
    before, after = parts(path), parts(out)
    for name in before:
        if "slicer" in name.lower() or name.startswith("xl/drawings") or name == "xl/workbook.xml":
            assert before[name] == after[name], name
    definition = after["xl/pivotCache/pivotCacheDefinition1.xml"].decode()
    # Excel found this: the id slicers use for the cache lives in the cache definition, and a
    # second extension with the same URI makes Excel drop the file's drawing and pivots
    assert definition.count('pivotCacheId="2140868057"') == 1
    assert definition.count("{725AE2AE-9491-48be-B2B4-4EB974FC3084}") == 1
    assert xlpivot.check(out).ok


def test_a_new_item_in_a_slicer_field_joins_the_slicer_and_every_pivot_on_the_cache(tmp_path):
    path = slicer_edited(tmp_path, new_region=True)
    before = parts(path)
    out = tmp_path / "out.xlsx"
    report = xlpivot.refresh(path, out)
    assert report.ok, str(report)
    assert xlpivot.check(out).ok
    after = parts(out)
    cache = "xl/slicerCaches/slicerCache1.xml"
    assert len(re.findall(r"<i x=", before[cache].decode())) == 3
    items = re.findall(r'<i x="\d+"( s="1")?/>', after[cache].decode())
    assert len(items) == 4 and all(items), "every item was selected, so the new one is too"
    changed = {n for n in before if before[n] != after.get(n)}
    assert not any(n.startswith(("xl/charts/", "xl/drawings/")) for n in changed)


GENIE = pathlib.Path(__file__).parent / "golden" / "refresh" / "genie-finance-report.xlsx"


def test_sheets_of_pivots_on_other_sources_stay_byte_for_byte(tmp_path):
    """A finance report made by Genie Code: one amount of GL Monthly changes.

    The pivots on GL Monthly are refreshed. The sheets of the pivots on the other two sources hold
    the same cells as before, so they must not be rewritten, not even in equivalent XML.
    """
    data = parts(GENIE)
    sheet = data["xl/worksheets/sheet6.xml"].decode()
    old = '<c r="G5" t="n"><v>34546.5</v></c>'
    assert old in sheet
    data["xl/worksheets/sheet6.xml"] = sheet.replace(old, old.replace("34546.5", "35781")).encode()
    edited_path = tmp_path / "edited.xlsx"
    with zipfile.ZipFile(edited_path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, blob in data.items():
            z.writestr(name, blob)
    out = tmp_path / "out.xlsx"
    report = xlpivot.refresh(edited_path, out)
    assert report.ok, str(report)
    after = parts(out)
    changed = {n for n in data if data[n] != after.get(n)}
    assert "xl/worksheets/sheet1.xml" not in changed  # P&L by month, another source
    assert "xl/worksheets/sheet3.xml" not in changed  # Variance, another source
    assert {"xl/worksheets/sheet2.xml", "xl/worksheets/sheet4.xml"} <= changed
    assert xlpivot.check(out).ok
