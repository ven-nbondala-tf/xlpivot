"""A slicer points into the items of its field in every connected pivot: the list must stay.

Excel says "We found a problem" and cannot open the file when a connected pivot table has no
``<items>`` for the slicer's field. ``refresh`` wrote such files in 0.18.0 to 0.18.2.
"""

import re
import shutil
import zipfile
from pathlib import Path

import pytest
from helpers import workbook
from test_slicers import _new_region, parts

import xlpivot

GOLDEN = Path(__file__).parent / "golden" / "refresh"


def _field_name(block):
    return re.search(r'name="([^"]*)"', block).group(1)


def _item_count(block):
    """The items a pivot field lists: the group items of a grouped date, else the shared items."""
    for tag in ("groupItems", "sharedItems"):
        found = re.search(rf"<{tag}\b.*?</{tag}>", block, re.DOTALL)
        if found:
            return len(re.findall(r"<[a-z]\s+v=", found.group(0)))
    return 0


def item_problems(path):
    """Every (slicer field, pivot) whose pivot table lacks a full item list, read from the XML."""
    data = parts(path)
    caches = {}
    for name, blob in data.items():
        if re.fullmatch(r"xl/pivotCache/pivotCacheDefinition\d+\.xml", name):
            text = blob.decode()
            ident = re.search(r'x14:pivotCacheDefinition[^>]*pivotCacheId="(\d+)"', text)
            fields = re.findall(r"<cacheField\b.*?</cacheField>", text, re.DOTALL)
            if ident:
                caches[ident.group(1)] = [(_field_name(f), _item_count(f)) for f in fields]
    tables = {}
    for name, blob in data.items():
        if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", name):
            tables[
                re.search(r'<pivotTableDefinition[^>]*?\bname="([^"]*)"', blob.decode()).group(1)
            ] = blob.decode()
    bad = []
    for name, blob in data.items():
        if not name.startswith("xl/slicerCaches/"):
            continue
        text = blob.decode()
        field = re.search(r'sourceName="([^"]*)"', text).group(1)
        fields = caches[re.search(r'pivotCacheId="(\d+)"', text).group(1)]
        index = [f for f, _ in fields].index(field)
        for pivot in re.findall(r'<pivotTable\b[^>]*?\bname="([^"]*)"', text):
            blocks = re.findall(
                r"<pivotField\b[^>]*?/>|<pivotField\b.*?</pivotField>", tables[pivot], re.DOTALL
            )
            block = blocks[index]
            count = re.search(r'<items count="(\d+)"', block)
            if not count or '<item t="default"/></items>' not in block:
                bad.append((field, pivot))
            elif int(count.group(1)) != fields[index][1] + 1:
                bad.append((field, pivot))
    return bad


def slicer_file(tmp_path, *, partial=False, off_axis=True):
    wb = workbook()
    ws, data = wb["Summary"], wb["Data"]
    a = xlpivot.add(
        data, target=ws["A3"], name="ByRegion", rows=["Region"], values={"Revenue": "sum"}
    )
    b = xlpivot.add(
        data,
        target=ws["A16"],
        name="ByChannel",
        rows=["Channel"] if off_axis else ["Region"],
        values={"Revenue": "sum"},
    )
    xlpivot.add_chart(ws, b, kind="column", anchor="H3")
    xlpivot.add_slicer(ws, b, "Region", anchor="P3", connect=[a])
    xlpivot.add_slicer(ws, a, "Quarter", anchor="P18", connect=[b])
    path = tmp_path / "s.xlsx"
    xlpivot.save(wb, path)
    if partial:
        data_parts = parts(path)
        cache = next(
            n
            for n in data_parts
            if n.startswith("xl/slicerCaches/") and b'sourceName="Region"' in data_parts[n]
        )
        data_parts[cache] = re.sub(
            rb'<i x="(\d+)" s="1"/>', rb'<i x="\1"/>', data_parts[cache], count=1
        )
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
            for n, blob in data_parts.items():
                z.writestr(n, blob)
    return path


def change_amount(path, out):
    data = parts(path)
    sheet = next(
        n for n, b in data.items() if n.startswith("xl/worksheets/sheet") and b"<t>Units</t>" in b
    )
    data[sheet], n = re.subn(
        rb'(<c r="E2"[^>]*>)<v>[^<]*</v>', rb"\g<1><v>12345</v>", data[sheet], count=1
    )
    assert n == 1
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for name, blob in data.items():
            z.writestr(name, blob)


@pytest.mark.parametrize("partial", [False, True])
@pytest.mark.parametrize("off_axis", [False, True])
@pytest.mark.parametrize("change", ["none", "amount", "new item"])
def test_refresh_keeps_the_item_list_of_every_slicer_field(tmp_path, partial, off_axis, change):
    path = slicer_file(tmp_path, partial=partial, off_axis=off_axis)
    assert item_problems(path) == []
    edited = tmp_path / "edited.xlsx"
    if change == "none":
        shutil.copyfile(path, edited)
    elif change == "amount":
        change_amount(path, edited)
    else:
        _new_region(path, edited)
    out = tmp_path / "out.xlsx"
    report = xlpivot.refresh(edited, out)
    assert report.ok, str(report)
    assert item_problems(out) == []
    assert xlpivot.check(out).problems == []
    again = tmp_path / "again.xlsx"  # a second refresh changes nothing that matters
    xlpivot.refresh(out, again)
    assert item_problems(again) == []


def test_check_refuses_a_slicer_field_without_items(tmp_path):
    path = slicer_file(tmp_path)
    data = parts(path)
    table = next(
        n for n, b in data.items() if b'name="ByChannel"' in b and n.startswith("xl/pivotTables/")
    )
    text = data[table].decode()
    damaged = re.sub(
        r"<pivotField showAll=\"0\"><items.*?</items></pivotField>",
        '<pivotField showAll="0"/>',
        text,
        count=1,
        flags=re.DOTALL,
    )
    assert damaged != text
    data[table] = damaged.encode()
    broken = tmp_path / "broken.xlsx"
    with zipfile.ZipFile(broken, "w", zipfile.ZIP_DEFLATED) as z:
        for n, blob in data.items():
            z.writestr(n, blob)
    report = xlpivot.check(broken)
    assert not report.ok
    assert "slicer field Region has no items on pivot ByChannel" in str(report)
    assert item_problems(broken)
    fixed = tmp_path / "fixed.xlsx"
    assert xlpivot.refresh(broken, fixed).ok
    assert xlpivot.check(fixed).ok and item_problems(fixed) == []


def test_refresh_repairs_the_file_genie_wrote_with_0_18_2(tmp_path):
    report = xlpivot.check(GOLDEN / "genie-pivot-chart-slicer.xlsx")
    assert not report.ok and "slicer field Entity has no items" in str(report)
    out = tmp_path / "out.xlsx"
    assert xlpivot.refresh(GOLDEN / "genie-pivot-chart-slicer.xlsx", out).ok
    assert xlpivot.check(out).ok
    assert item_problems(out) == []


def test_dashboards_keep_the_items_after_every_kind_of_refresh(tmp_path):
    examples = Path(__file__).parent.parent / "examples" / "dashboards"
    for name in ("finance-dashboard", "cost-dashboard"):
        src = examples / f"{name}.xlsx"
        assert item_problems(src) == []
        out = tmp_path / f"{name}.xlsx"
        assert xlpivot.refresh(src, out).ok
        assert item_problems(out) == []
        assert xlpivot.check(out).ok


def test_slicers_on_grouped_dates_keep_their_items_through_a_refresh(tmp_path):
    import datetime as dt

    wb = workbook()
    ws = wb["Summary"]
    days = wb.create_sheet("Days")
    days.append(["Date", "Revenue", "Region"])
    for i in range(1, 30):
        days.append([dt.datetime(2026, 1 + i % 6, 1 + i % 27), float(i), f"R{i % 3}"])
    grouping = {"Date": ["years", "months"]}
    a = xlpivot.add(
        days,
        target=ws["A30"],
        name="ByMonth",
        rows=["Date"],
        values={"Revenue": "sum"},
        group_dates=grouping,
    )
    b = xlpivot.add(
        days,
        target=ws["A3"],
        name="ByRegion",
        rows=["Region"],
        values={"Revenue": "sum"},
        group_dates=grouping,
        group_unused=True,
    )
    xlpivot.add_slicer(ws, a, "Months (Date)", anchor="P3", connect=[b])
    path = tmp_path / "g.xlsx"
    xlpivot.save(wb, path)
    assert item_problems(path) == []
    out = tmp_path / "out.xlsx"
    assert xlpivot.refresh(path, out).ok
    assert item_problems(out) == []
    assert xlpivot.check(out).problems == []


def test_a_hostile_slicer_cache_is_checked_in_bounded_time(tmp_path):
    import time

    path = slicer_file(tmp_path)
    data = parts(path)
    cache = next(n for n in data if n.startswith("xl/slicerCaches/"))
    text = data[cache].decode()
    flood = '<pivotTable tabId="2" name="ByChannel"/>' * 50000
    data[cache] = text.replace("</pivotTables>", flood + "</pivotTables>", 1).encode()
    hostile = tmp_path / "hostile.xlsx"
    with zipfile.ZipFile(hostile, "w", zipfile.ZIP_DEFLATED) as z:
        for n, blob in data.items():
            z.writestr(n, blob)
    start = time.perf_counter()
    report = xlpivot.check(hostile)
    assert time.perf_counter() - start < 20
    assert report.problems == []  # the repeated name is looked at once


def test_a_slicer_cache_that_is_not_xml_does_not_break_check(tmp_path):
    path = slicer_file(tmp_path)
    data = parts(path)
    cache = next(n for n in data if n.startswith("xl/slicerCaches/"))
    data[cache] = b"<slicerCacheDefinition"
    broken = tmp_path / "broken.xlsx"
    with zipfile.ZipFile(broken, "w", zipfile.ZIP_DEFLATED) as z:
        for n, blob in data.items():
            z.writestr(n, blob)
    assert xlpivot.check(broken).problems == []
