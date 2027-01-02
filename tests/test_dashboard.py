"""The dashboard section of a report spec: sheets, KPI tiles, charts, slicers and errors."""

import csv
import datetime
import re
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


def test_charts_on_one_source_must_group_dates_the_same_way(sales):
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
    with pytest.raises(xlpivot.ReportSpecError, match="group dates the same way"):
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
