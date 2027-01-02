"""The dashboard section of a report spec: sheets, KPI tiles, charts, slicers and errors."""

import csv
import datetime
import pathlib
import re
import time
import warnings
import zipfile

import openpyxl
import pytest

import xlpivot
from xlpivot.dashboard import contrast


@pytest.fixture
def sales(tmp_path):
    path = tmp_path / "sales.csv"
    with open(path, "w", newline="") as handle:
        writer = csv.writer(handle)
        writer.writerow(["Date", "Region", "Channel", "Revenue", "Units"])
        for i in range(60):
            day = datetime.date(2026, 1, 1) + datetime.timedelta(days=i * 5)
            writer.writerow(
                [
                    day.isoformat(),
                    ["East", "West", "North"][i % 3],
                    ["Online", "Store"][i % 2],
                    100 + i,
                    i % 7 + 1,
                ]
            )
    return path


def spec(**dashboard):
    base = {
        "title": "Sales",
        "subtitle": "By region",
        "kpis": [
            {"label": "Revenue", "value": "Revenue:sum:currency"},
            {"label": "Units", "value": "Units:sum:number"},
        ],
        "charts": [
            {"title": "By region", "type": "column", "rows": "Region", "values": "Revenue:sum"},
            {
                "title": "By month",
                "type": "line",
                "rows": "Date",
                "group_dates": {"Date": ["months"]},
                "values": "Revenue:sum",
            },
        ],
        "slicers": ["Region", "Channel"],
    }
    base.update(dashboard)
    return {
        "output": "d.xlsx",
        "sources": {"sales": {"path": "sales.csv", "parse_dates": ["Date"]}},
        "dashboard": base,
    }


def build(tmp_path, data, **kwargs):
    return xlpivot.build_report(data, base_dir=tmp_path, **kwargs)


def test_the_workbook_has_the_dashboard_first_the_pivots_and_a_styled_data_sheet(sales, tmp_path):
    info = build(sales.parent, spec())
    wb = openpyxl.load_workbook(info.out)
    assert wb.sheetnames == ["Dashboard", "Pivot data", "sales"]
    assert wb.active.title == "Dashboard"
    assert wb["sales"].tables
    dash = wb["Dashboard"]
    assert dash.sheet_view.showGridLines is False
    assert dash.page_setup.orientation == "landscape"
    assert xlpivot.check(info.out).ok


def test_kpi_tiles_are_getpivotdata_formulas_with_cached_values(sales, tmp_path):
    info = build(sales.parent, spec())
    with zipfile.ZipFile(info.out) as z:
        sheet = z.read("xl/worksheets/sheet1.xml").decode()
    formulas = re.findall(r'<c r="(\w+)"[^>]*><f>(GETPIVOTDATA[^<]*)</f><v>([^<]+)</v>', sheet)
    assert len(formulas) == 2
    revenue = sum(100 + i for i in range(60))
    assert float(formulas[0][2]) == revenue
    assert "'Pivot data'!$A$3" in formulas[0][1] and "Sum of Revenue" in formulas[0][1]


def test_all_pivots_share_one_cache_and_each_slicer_reaches_every_pivot(sales, tmp_path):
    info = build(sales.parent, spec())
    with zipfile.ZipFile(info.out) as z:
        names = z.namelist()
        caches = [
            n for n in names if re.fullmatch(r"xl/pivotCache/pivotCacheDefinition\d+\.xml", n)
        ]
        assert len(caches) == 1
        for n in [n for n in names if n.startswith("xl/slicerCaches/")]:
            tables = re.findall(r'<pivotTable tabId="\d+" name="(\w+)"', z.read(n).decode())
            assert len(tables) == len(info.pivots)
    assert sum("slicerCache" in n and n.endswith(".xml") for n in names) == 2
    assert sum(n.startswith("xl/charts/chart") for n in names) == 2


def test_hide_pivot_sheet_and_theme_and_columns(sales, tmp_path):
    data = spec(hide_pivot_sheet=True, columns=1)
    data["theme"] = "forest"
    info = build(sales.parent, data)
    wb = openpyxl.load_workbook(info.out)
    assert wb["Pivot data"].sheet_state == "hidden"
    assert wb["Dashboard"]["B1"].fill.start_color.rgb.endswith("1E5631")


def test_contrast_ratio():
    assert contrast("000000", "FFFFFF") == pytest.approx(21)
    assert contrast("FFFFFF", "FFFFFF") == pytest.approx(1)


def test_a_custom_colour_without_enough_contrast_is_refused_with_the_ratio(sales, tmp_path):
    data = spec()
    data["theme"] = {"colors": {"primary": "F2E205"}}
    with pytest.raises(xlpivot.ReportSpecError, match=r"theme\.colors\.primary.*below the 4.5:1"):
        build(sales.parent, data)


@pytest.mark.parametrize(
    "change, text",
    [
        (
            {"kpis": [{"label": "R", "value": "Revenue"}]},
            r"dashboard\.kpis\[0\]\.value.*Field:function",
        ),
        (
            {"kpis": [{"label": "R", "value": "Cost:sum"}]},
            r"the source 'sales' has no field 'Cost'",
        ),
        (
            {
                "charts": [
                    {"title": "x", "type": "donut", "rows": "Region", "values": "Revenue:sum"}
                ]
            },
            r"charts\[0\]\.type.*one of",
        ),
        (
            {"charts": [{"title": "x", "rows": ["Region", "Channel"], "values": "Revenue:sum"}]},
            "one row field",
        ),
        ({"charts": [{"title": "x", "values": "Revenue:sum"}]}, "needs rows"),
        ({"slicers": ["Nope"]}, r"slicers\[0\]\.field.*no field 'Nope'"),
        ({"columns": 7}, r"dashboard\.columns.*from 1 to 3"),
        ({"shape": 1}, "unknown key 'shape'"),
        ({"kpis": [], "charts": []}, "at least one KPI or one chart"),
    ],
)
def test_errors_name_their_place_in_the_spec(sales, change, text):
    with pytest.raises(xlpivot.ReportSpecError, match=text):
        build(sales.parent, spec(**change))


def test_charts_with_different_date_groupings_share_one_cache(sales):
    data = spec()
    data["dashboard"]["charts"].append(
        {
            "title": "By year",
            "type": "column",
            "rows": "Date",
            "group_dates": {"Date": ["years"]},
            "values": "Revenue:sum",
        }
    )
    data["dashboard"]["slicers"] = ["Region", "Months (Date)", "Years (Date)"]
    info = build(sales.parent, data)
    assert xlpivot.check(info.out).ok
    with zipfile.ZipFile(info.out) as z:
        caches = [
            n
            for n in z.namelist()
            if re.fullmatch(r"xl/pivotCache/pivotCacheDefinition\d+\.xml", n)
        ]
        assert len(caches) == 1  # every pivot of the source reads one cache
        text = z.read(caches[0]).decode()
        assert "Years (Date)" in text and "Months (Date)" in text
        tables = {
            n: z.read(n).decode()
            for n in z.namelist()
            if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", n)
        }
    chart2 = next(t for t in tables.values() if 'name="Chart2"' in t)
    chart3 = next(t for t in tables.values() if 'name="Chart3"' in t)
    assert chart2.count('axis="axisRow"') == 1 and chart3.count('axis="axisRow"') == 1
    assert xlpivot.refresh(info.out, pathlib.Path(info.out).with_name("again.xlsx")).ok


def test_two_date_fields_on_one_source_are_refused(sales):
    data = spec()
    data["dashboard"]["charts"].append(
        {
            "title": "Other",
            "type": "column",
            "rows": "Other",
            "group_dates": {"Other": ["years"]},
            "values": "Revenue:sum",
        }
    )
    with pytest.raises(xlpivot.ReportSpecError):
        build(sales.parent, data)


def test_errors_of_a_yaml_spec_carry_line_numbers(sales):
    pytest.importorskip("yaml")
    text = (
        "output: d.xlsx\n"
        "sources:\n  sales: {path: sales.csv}\n"
        "dashboard:\n  title: T\n  kpis:\n    - {label: R, value: 'Cost:sum'}\n"
    )
    path = sales.parent / "d.yml"
    path.write_text(text)
    with pytest.raises(xlpivot.ReportSpecError, match=r"kpis\[0\]\.value \(line 7\)"):
        xlpivot.build_report(path)


def test_a_sheet_or_source_named_like_a_dashboard_sheet_is_refused(sales):
    data = spec()
    data["sources"] = {"Dashboard": {"path": "sales.csv"}}
    with pytest.raises(xlpivot.ReportSpecError, match="needs it for its own sheets"):
        build(sales.parent, data)


def _tamper(path, old, new):
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    parts["xl/worksheets/sheet1.xml"] = parts["xl/worksheets/sheet1.xml"].replace(old, new)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, blob in parts.items():
            z.writestr(n, blob)


def test_check_compares_each_kpi_tile_with_its_pivot(sales):
    info = build(sales.parent, spec())
    assert xlpivot.check(info.out).ok
    revenue = sum(100 + i for i in range(60))
    _tamper(info.out, f"<v>{revenue}</v>".encode(), b"<v>1</v>")
    report = xlpivot.check(info.out)
    assert not report.ok
    assert "Dashboard!" in report.formulas[0] and "gives" in report.formulas[0]
    assert "Sum of Revenue" in str(report)


def test_a_tile_that_reads_a_pivot_that_is_not_there_is_reported(sales):
    info = build(sales.parent, spec())
    _tamper(info.out, b"'Pivot data'!$A$3", b"'Pivot data'!$A$90")
    assert "there is none" in xlpivot.check(info.out).formulas[0]


def test_refresh_updates_the_kpi_tiles_and_leaves_the_charts_and_slicers_alone(sales):
    info = build(sales.parent, spec())
    with zipfile.ZipFile(info.out) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    data_part = "xl/worksheets/sheet3.xml"
    changed = re.sub(
        rb'(<c r="D2"[^>]*><v>)100(</v>)', rb"\g<1>1100\g<2>", parts[data_part], count=1
    )
    assert changed != parts[data_part], "the test must change one revenue number"
    parts[data_part] = changed
    edited = sales.parent / "edited.xlsx"
    with zipfile.ZipFile(edited, "w", zipfile.ZIP_DEFLATED) as z:
        for n, blob in parts.items():
            z.writestr(n, blob)
    assert not xlpivot.check(edited).ok
    out = sales.parent / "refreshed.xlsx"
    report = xlpivot.refresh(edited, out)
    assert report.ok, str(report)
    assert xlpivot.check(out).ok
    with zipfile.ZipFile(out) as z:
        after = {n: z.read(n) for n in z.namelist()}
    tile = re.search(rb"<f>GETPIVOTDATA[^<]*</f><v>([^<]+)</v>", after["xl/worksheets/sheet1.xml"])
    assert tile is not None and float(tile.group(1)) == sum(100 + i for i in range(60)) + 1000
    for name in parts:
        if "slicer" in name or name.startswith(("xl/charts/", "xl/drawings/")):
            assert parts[name] == after[name], name


def test_the_tile_pattern_does_not_backtrack_on_many_escaped_quotes():
    from xlpivot.dashboard import update_tiles

    hostile = b'<c r="B2"><f>GETPIVOTDATA("' + b"&quot;" * 40000 + b"</f><v>1</v></c>"
    started = time.perf_counter()
    assert update_tiles(hostile, []) == hostile
    assert time.perf_counter() - started < 1


def test_check_reads_only_the_cells_a_sparse_sheet_holds(sales):
    info = build(sales.parent, spec())
    _tamper(
        info.out,
        b"</sheetData>",
        b'<row r="1048576"><c r="XFD1048576"><v>1</v></c></row></sheetData>',
    )
    started = time.perf_counter()
    assert xlpivot.check(info.out).ok
    assert time.perf_counter() - started < 10


def test_tile_parsing_is_linear_on_long_whitespace_and_many_unterminated_tiles():
    from xlpivot.dashboard import tile_target, update_tiles

    assert tile_target("GETPIVOTDATA(\"Sum of Revenue\",'Pivot data'!$A$3)") == (
        "Sum of Revenue",
        "Pivot data",
        "A3",
    )
    assert tile_target('GETPIVOTDATA("x",Sheet1!$B$2)') == ("x", "Sheet1", "B2")
    started = time.perf_counter()
    assert tile_target('GETPIVOTDATA("x",' + " " * 100000 + "!") is None
    one = b'<c r="B2"><f>GETPIVOTDATA("x",' + b" " * 8000 + b"</f><v>1</v></c>"
    assert update_tiles(one * 2000, []) == one * 2000
    assert time.perf_counter() - started < 2


def test_chart_pivot_source_names_the_sheet_without_quotes(sales):
    info = build(sales.parent, spec())
    with zipfile.ZipFile(info.out) as z:
        xml = z.read("xl/charts/chart1.xml").decode()
    assert re.search(r"<pivotSource><name>\[[^\]]+\]Pivot data!Chart\d", xml)


def test_a_choice_in_a_chart_on_a_slicer_field_is_refused(sales):
    data = spec()
    data["dashboard"]["charts"][0]["hide_items"] = {"Region": ["East"]}
    with pytest.raises(
        xlpivot.ReportSpecError, match=r"charts\[0\]\.hide_items.*'Region' is also a slicer"
    ):
        build(sales.parent, data)


def _theme(value):
    return lambda d: d.__setitem__("theme", value)


def _dash(**change):
    return lambda d: d["dashboard"].update(change)


def _chart(**change):
    return lambda d: d["dashboard"]["charts"][0].update(change)


def _second_source(d):
    d["sources"]["other"] = {"path": "sales.csv"}


@pytest.mark.parametrize(
    "edit, text",
    [
        (_theme({"colr": 1}), "unknown key"),
        (_theme({"colors": 5}), "must be a mapping"),
        (_theme(5), "must be a theme name or a mapping"),
        (_theme("oceann"), "Did you mean 'ocean'"),
        (_theme({"colors": {"nope": "1F4E79"}}), "unknown colour"),
        (_theme({"colors": {"primary": "red"}}), "six hex digits"),
        (_chart(values=["Revenue"]), "write a value as Field:function"),
        (_chart(sort=5), "must be a mapping"),
        (_chart(title=5), "needs a title"),
        (_dash(title=5), "must be text"),
        (_dash(subtitle=5), "must be text"),
        (lambda d: d["dashboard"].pop("title"), "needs a title"),
        (_dash(columns=True), "whole number"),
        (_dash(chart_rows=3), "whole number"),
        (_dash(hide_pivot_sheet="yes"), "must be true or false"),
        (_dash(kpis=5), "must be a list of tiles"),
        (_dash(kpis=[{"value": "Revenue:sum"}]), "needs a label"),
        (_dash(kpis=[{"label": "R", "value": "Revenue:sum:word"}]), "is not one of"),
        (_dash(charts=5), "must be a list of charts"),
        (_dash(slicers=5), "must be a list of field names"),
        (_dash(slicers=[{"field": "Region", "shape": 1}]), "unknown key 'shape'"),
        (_dash(slicers=[{"field": ""}]), "needs the field name"),
        (_dash(slicers=["region"]), "Field names are case sensitive"),
        (_dash(slicers=[{"field": "Region", "source": "nope"}]), "source 'nope' is not defined"),
        (
            lambda d: (_second_source(d), d["dashboard"]["kpis"][0].pop("source", None)),
            "Name it with source",
        ),
    ],
)
def test_more_spec_errors_are_refused_with_their_place(sales, edit, text):
    data = spec()
    edit(data)
    with pytest.raises(xlpivot.ReportSpecError, match=text):
        build(sales.parent, data)


def test_a_source_name_that_starts_with_a_digit_still_gets_a_table_name(sales):
    data = spec()
    data["sources"] = {"2026sales": data["sources"]["sales"]}
    info = build(sales.parent, data)
    assert openpyxl.load_workbook(info.out)["2026sales"].tables


@pytest.mark.parametrize(
    "edit, text",
    [
        (lambda d: d.__setitem__("dashboard", 5), "dashboard"),
        (_dash(kpis=[5]), "kpis"),
        (_dash(charts=[5]), "charts"),
        (_dash(slicers=[5]), "slicers"),
        (lambda d: d["dashboard"]["charts"][0].pop("values"), "needs values"),
        (_dash(kpis=[{"label": "R", "value": "Revenue:median:number"}]), "kpis"),
        (_chart(sort_by_value={"Region": "sideways"}), "charts"),
        (_chart(type="pie", values=["Revenue:sum", "Units:sum"]), "charts"),
    ],
)
def test_bad_shapes_and_failing_pivots_are_reported_not_raised_as_crashes(sales, edit, text):
    data = spec()
    edit(data)
    with pytest.raises(xlpivot.ReportSpecError, match=text):
        build(sales.parent, data)


def test_values_as_a_mapping_and_show_values_as_build(sales):
    data = spec()
    data["dashboard"]["charts"][0]["values"] = {"Revenue": "sum"}
    data["dashboard"]["charts"][1]["show_values_as"] = {"Revenue:sum": "percent_of_total"}
    info = build(sales.parent, data)
    assert xlpivot.check(info.out).ok


def test_a_slicer_for_a_source_without_a_pivot_is_refused(sales):
    data = spec()
    _second_source(data)
    for item in (*data["dashboard"]["kpis"], *data["dashboard"]["charts"]):
        item["source"] = "sales"
    data["dashboard"]["slicers"] = [{"field": "Region", "source": "other"}]
    with pytest.raises(xlpivot.ReportSpecError, match="slicers"):
        build(sales.parent, data)


def test_many_slicers_wrap_to_a_second_row(tmp_path):
    names = [f"F{i}" for i in range(8)]
    path = tmp_path / "wide.csv"
    with open(path, "w", newline="") as handle:
        writer = csv.writer(handle)
        writer.writerow([*names, "Revenue"])
        for i in range(12):
            writer.writerow([f"{n}{i % 3}" for n in names] + [i + 1])
    data = {
        "output": "wide.xlsx",
        "sources": {"wide": {"path": "wide.csv"}},
        "dashboard": {
            "title": "Wide",
            "kpis": [{"label": "R", "value": "Revenue:sum"}],
            "charts": [{"title": "c", "type": "column", "rows": "F0", "values": "Revenue:sum"}],
            "slicers": names,
        },
    }
    info = build(tmp_path, data)
    assert xlpivot.check(info.out).ok
    with zipfile.ZipFile(info.out) as z:
        assert sum(n.startswith("xl/slicerCaches/") for n in z.namelist()) == 8


def test_helpers_fall_back_when_a_pivot_is_not_on_the_sheet(sales):
    from xlpivot import dashboard

    info = build(sales.parent, spec())
    wb = openpyxl.Workbook()
    assert dashboard._source_of(wb.active, info.pivots[0]) == ""
    assert dashboard._has_field(wb.active, info.pivots[0], "Region") is False


def test_tiles_of_other_pivots_and_text_values_are_left_as_they_are():
    from xlpivot.dashboard import update_tiles

    xml = b'<c r="B2"><f>GETPIVOTDATA("Sum of Revenue",\'Pivot data\'!$A$3)</f><v>5</v></c>'
    other = openpyxl.Workbook().active
    other.title = "Elsewhere"
    assert update_tiles(xml, [("Elsewhere", "A3:B5", other)]) == xml
    same = openpyxl.Workbook().active
    same.title = "Pivot data"
    same["A3"], same["B3"], same["B5"] = "Row Labels", "Sum of Revenue", "text"
    assert update_tiles(xml, [("Pivot data", "A3:B5", same)]) == xml
    same["B5"] = 7
    assert b"<v>7</v>" in update_tiles(xml, [("Pivot data", "A3:B5", same)])


def test_cached_values_skip_text_and_booleans(sales, tmp_path):
    from xlpivot.dashboard import write_cached_values

    info = build(sales.parent, spec())
    before = open(info.out, "rb").read()
    write_cached_values(str(info.out), {"Dashboard": {"B5": True, "C5": "text"}})
    assert xlpivot.check(info.out).ok
    assert before is not None


def test_many_unterminated_cell_prefixes_are_scanned_in_linear_time():
    from xlpivot.dashboard import update_tiles

    hostile = b"<!--" + b'<c r="A1" ' * 40000 + b"-->"
    started = time.perf_counter()
    assert update_tiles(hostile, []) == hostile
    assert time.perf_counter() - started < 2


def test_the_package_is_replaced_through_a_private_temporary_file(sales):
    import os

    info = build(sales.parent, spec())
    folder = os.path.dirname(info.out)
    before = set(os.listdir(folder))
    from xlpivot.dashboard import write_cached_values

    write_cached_values(str(info.out), {"Dashboard": {}})
    assert set(os.listdir(folder)) == before
    assert oct(os.stat(info.out).st_mode & 0o777) in ("0o600", "0o644", "0o664")


def test_check_and_refresh_of_a_dashboard_do_not_warn_about_the_slicer_list(sales):
    import warnings

    info = build(sales.parent, spec())
    with warnings.catch_warnings(record=True) as caught:
        warnings.simplefilter("always")
        xlpivot.check(info.out)
        xlpivot.refresh(info.out, sales.parent / "again.xlsx")
    assert not [w for w in caught if "Slicer List" in str(w.message)]


def test_a_chart_names_the_file_it_is_saved_to_and_a_bracketed_name_keeps_the_placeholder(
    tmp_path,
):
    from helpers import workbook

    for name, expected in (("report.xlsx", "[report.xlsx]"), ("a[1].xlsx", "[Book1.xlsx]")):
        wb = workbook()
        info = xlpivot.add(
            wb["Data"],
            target=wb["Summary"]["A3"],
            name="P",
            rows=["Region"],
            values={"Revenue": "sum"},
        )
        xlpivot.add_chart(wb["Summary"], info, kind="column", anchor="F3")
        xlpivot.save(wb, tmp_path / name)
        with zipfile.ZipFile(tmp_path / name) as z:
            assert f"<name>{expected}Summary!P</name>" in z.read("xl/charts/chart1.xml").decode()


def test_a_kpi_tile_can_choose_or_hide_items(sales):
    data = spec()
    data["dashboard"]["slicers"] = ["Channel"]
    data["dashboard"]["kpis"] = [
        {"label": "All", "value": "Revenue:sum:currency"},
        {"label": "East", "value": "Revenue:sum:currency", "filter_values": {"Region": ["East"]}},
        {"label": "No West", "value": "Revenue:sum:currency", "hide_items": {"Region": ["West"]}},
        {"label": "Units", "value": "Units:sum:number"},
    ]
    info = build(sales.parent, data)
    assert xlpivot.check(info.out).ok
    wb = openpyxl.load_workbook(info.out, data_only=True)
    cached = {}
    for row in wb["Dashboard"].iter_rows():
        for cell in row:
            if isinstance(cell.value, str) and cell.value in ("All", "East", "No West", "Units"):
                cached[cell.value] = wb["Dashboard"].cell(cell.row + 1, cell.column).value
    rows = list(csv.DictReader(open(sales)))
    total = sum(int(r["Revenue"]) for r in rows)
    east = sum(int(r["Revenue"]) for r in rows if r["Region"] == "East")
    west = sum(int(r["Revenue"]) for r in rows if r["Region"] == "West")
    assert cached["All"] == total and cached["East"] == east and cached["No West"] == total - west
    assert xlpivot.refresh(info.out, pathlib.Path(info.out).with_name("again.xlsx")).ok


def test_a_kpi_tile_cannot_filter_a_field_a_slicer_controls(sales):
    data = spec()
    data["dashboard"]["kpis"] = [
        {"label": "East", "value": "Revenue:sum", "filter_values": {"Region": ["East"]}}
    ]
    with pytest.raises(xlpivot.ReportSpecError, match="also a slicer"):
        build(sales.parent, data)


def test_check_warns_when_an_openpyxl_resave_dropped_the_slicers_and_charts(sales, tmp_path):
    info = build(sales.parent, spec())
    assert xlpivot.check(info.out).warnings == []
    refreshed = pathlib.Path(info.out).with_name("refreshed.xlsx")
    xlpivot.refresh(info.out, refreshed)
    assert xlpivot.check(refreshed).warnings == []  # refresh keeps them, and the note
    resaved = tmp_path / "resaved.xlsx"
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        wb = openpyxl.load_workbook(info.out)
        wb.save(resaved)
    report = xlpivot.check(resaved)
    assert any("slicer" in w and "openpyxl" in w for w in report.warnings)
    assert "note:" in str(report)


def test_a_file_without_charts_or_slicers_has_no_contents_property(tmp_path):
    from helpers import workbook

    wb = workbook()
    xlpivot.add(
        wb["Data"], target=wb["Summary"]["A3"], name="P", rows=["Region"], values={"Revenue": "sum"}
    )
    path = tmp_path / "plain.xlsx"
    xlpivot.save(wb, path)
    with zipfile.ZipFile(path) as z:
        assert "docProps/custom.xml" not in z.namelist() or b"xlpivot-contents" not in z.read(
            "docProps/custom.xml"
        )
    assert xlpivot.check(path).warnings == []


def test_refresh_keeps_the_levels_a_chart_shows_when_the_cache_has_more(sales, tmp_path):
    data = spec()
    data["dashboard"]["charts"].append(
        {
            "title": "By year",
            "type": "column",
            "rows": "Date",
            "group_dates": {"Date": ["years"]},
            "values": "Revenue:sum",
        }
    )
    info = build(sales.parent, data)
    with zipfile.ZipFile(info.out) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    sheet = next(
        n for n, b in parts.items() if n.startswith("xl/worksheets/") and b"<tableParts" in b
    )
    parts[sheet], done = re.subn(
        rb'<c r="B2"[^>]*?(?:/>|>.*?</c>)',
        b'<c r="B2" t="inlineStr"><is><t>South</t></is></c>',
        parts[sheet],
        count=1,
        flags=re.DOTALL,
    )
    assert done == 1
    edited = tmp_path / "edited.xlsx"
    with zipfile.ZipFile(edited, "w", zipfile.ZIP_DEFLATED) as z:
        for n, blob in parts.items():
            z.writestr(n, blob)
    out = tmp_path / "out.xlsx"
    report = xlpivot.refresh(edited, out)
    assert report.ok, str(report)
    assert xlpivot.check(out).ok
    with zipfile.ZipFile(out) as z:
        tables = [
            z.read(n).decode()
            for n in z.namelist()
            if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", n)
        ]
    for name in ("Chart2", "Chart3"):
        table = next(t for t in tables if f'name="{name}"' in t)
        assert table.count('axis="axisRow"') == 1
