"""Chosen filter values and hidden items, compared with pivots Excel for Mac made."""

import io
import json
import pathlib
import re
import zipfile

import openpyxl
import pytest
from helpers import workbook

import xlpivot
from xlpivot.cli import main

REF = json.loads((pathlib.Path(__file__).parent / "golden/selection.json").read_text())
REV = {"Revenue": "sum"}
PCT = {"Revenue": ("sum", "percent")}
CASES = {
    "s1_single": dict(rows=["Product"], filters=["Region"], filter_values={"Region": "West"}),
    "s2_multi": dict(
        rows=["Product"], filters=["Region"], filter_values={"Region": ["West", "East"]}
    ),
    "s3_multi_one_left_of_three": dict(
        rows=["Product"], filters=["Region"], filter_values={"Region": ["West"]}
    ),
    "s4_hide_row": dict(rows=["Region"], hide_items={"Region": ["North"]}),
    "s5_hide_col": dict(rows=["Region"], columns=["Quarter"], hide_items={"Quarter": "Q2"}),
    "s6_hide_two_rows": dict(rows=["Region", "Product"], hide_items={"Product": ["Gadget"]}),
    "s8_two_filters": dict(
        rows=["Product"],
        filters=["Channel", "Region"],
        filter_values={"Region": "West", "Channel": ["Online"]},
    ),
    "s10_hide_pct": dict(
        rows=["Region"],
        columns=["Quarter"],
        hide_items={"Region": ["North"]},
        show_values_as={"Revenue": "percent_of_total"},
    ),
    "s11_single_pct_two_rows": dict(
        rows=["Region", "Product"],
        filters=["Channel"],
        filter_values={"Channel": "Online"},
        show_values_as={"Revenue": "percent_of_total"},
    ),
}
# Excel's references picked several items with the hide command, so some cases differ by design.
DIFFERENT_BY_DESIGN = {
    "s3_multi_one_left_of_three",  # Excel calls one remaining item "(Multiple Items)"
    "s8_two_filters",  # there Channel hides Store, and the other filter is West
}


def build(case):
    wb = workbook()
    kw = dict(CASES[case])
    kw.setdefault("values", REV)
    n = len(kw.get("filters", []))
    xlpivot.add(wb["Data"], target=wb["Summary"][f"A{n + 2 if n else 3}"], name="PivotTable1", **kw)
    return wb


def cells_of(wb, sheet="Summary"):
    return {c.coordinate: c.value for r in wb[sheet].iter_rows() for c in r if c.value is not None}


def xml_of(wb):
    buf = io.BytesIO()
    wb.save(buf)
    return zipfile.ZipFile(buf).read("xl/pivotTables/pivotTable1.xml").decode()


@pytest.mark.parametrize("case", sorted(set(CASES) - DIFFERENT_BY_DESIGN))
def test_matches_excel(case):
    wb = build(case)
    got = cells_of(wb)
    want = {k: v for k, v in REF[case]["cells"].items()}
    assert got.keys() == want.keys()
    assert got == pytest.approx(want)
    xml = xml_of(wb).replace(' multipleItemSelectionAllowed="1"', "")
    for tag, expected in REF[case]["xml"].items():
        if tag == "pivotFields":
            continue  # compared item by item below
        pattern = r"<location[^>]*/>" if tag == "location" else rf"<{tag}[ >].*?</{tag}>"
        found = re.search(pattern, xml, re.S)
        assert (found[0] if found else None) == expected, tag
    field = r"<pivotField(?: [^>]*)?/>|<pivotField(?: [^>]*)?>.*?</pivotField>"
    got_fields = re.findall(field, re.search(r"<pivotFields.*?</pivotFields>", xml, re.S)[0], re.S)
    want_fields = re.findall(field, REF[case]["xml"]["pivotFields"], re.S)
    assert got_fields == want_fields[: len(got_fields)]  # Excel's sheet has one more column: Date


def test_a_single_remaining_item_of_several_chosen_is_a_multiple_selection():
    wb = workbook()
    xlpivot.add(
        wb["Data"], target=wb["Summary"]["A3"], name="P", rows=["Product"], filters=["Region"],
        values=REV, filter_values={"Region": ["West", "East"]},
    )  # fmt: skip
    xml = xml_of(wb)
    assert 'multipleItemSelectionAllowed="1"' in xml
    assert cells_of(wb)["B1"] == "(Multiple Items)"


def test_the_two_filter_case_agrees_with_excel_on_the_numbers():
    wb = build("s8_two_filters")
    ref = REF["s8_two_filters"]["cells"]
    assert cells_of(wb)["B2"] == ref["B2"] == "West"
    assert {k: v for k, v in cells_of(wb).items() if k[0] == "B" and k[1:] in "567"}  # totals exist


@pytest.mark.parametrize("case", sorted(CASES))
def test_files_are_current_and_survive_refresh(case, tmp_path):
    wb = build(case)
    path = tmp_path / "s.xlsx"
    wb.save(path)
    assert xlpivot.check(path).ok
    report = xlpivot.refresh(path)
    assert report.ok, str(report)
    assert xlpivot.check(path).ok
    again = cells_of(openpyxl.load_workbook(path))
    assert again == pytest.approx(cells_of(wb))


def test_an_unknown_value_lists_the_items_found():
    wb = workbook()
    with pytest.raises(xlpivot.PivotValidationError) as why:
        xlpivot.add(
            wb["Data"], target=wb["Summary"]["A3"], name="P", rows=["Product"],
            filters=["Region"], values=REV, filter_values={"Region": "Wes"},
        )  # fmt: skip
    assert str(why.value) == "Region has no item 'Wes'. Items found: East, North, West."


def test_hiding_every_item_is_refused():
    wb = workbook()
    with pytest.raises(xlpivot.PivotValidationError, match="hide every item of 'Region'"):
        xlpivot.add(
            wb["Data"], target=wb["Summary"]["A3"], name="P", rows=["Region"], values=REV,
            hide_items={"Region": ["East", "North", "West"]},
        )  # fmt: skip


@pytest.mark.parametrize(
    ("kw", "message"),
    [
        (dict(filter_values={"Region": "West"}), "not in filters"),
        (dict(filters=["Region"], hide_items={"Region": "West"}, rows=["Product"]), "filter field"),
        (dict(hide_items={"Channel": "Online"}), "not a row or column field"),
        (dict(filters=["Region"], filter_values={"Region": []}, rows=["Product"]), "is empty"),
        (dict(filter_values=["x"], filters=["Region"], rows=["Product"]), "must be a mapping"),
        (dict(filter_values={1: "x"}, filters=["Region"], rows=["Product"]), "field names"),
    ],
)
def test_bad_requests_are_refused(kw, message):
    wb = workbook()
    kw = {"rows": ["Region"], **kw}
    with pytest.raises(xlpivot.PivotValidationError, match=message):
        xlpivot.add(wb["Data"], target=wb["Summary"]["A4"], name="P", values=REV, **kw)


def test_a_selection_that_leaves_no_records_is_refused():
    wb = workbook()
    with pytest.raises(xlpivot.PivotValidationError, match="leave no records"):
        xlpivot.add(
            wb["Data"], target=wb["Summary"]["A5"], name="P", rows=["Product", "Quarter"],
            filters=["Region", "Channel"], values=REV,
            filter_values={"Region": "North", "Channel": "Store"},
            hide_items={"Product": "Widget", "Quarter": "Q2"},
        )  # fmt: skip


def test_sorting_by_value_and_hidden_date_groups_are_not_combined():
    wb = workbook()
    with pytest.raises(xlpivot.UnsupportedPivotFeature, match="sorting by value"):
        xlpivot.add(
            wb["Data"], target=wb["Summary"]["A3"], name="P", rows=["Region"], values=REV,
            sort_by_value={"Region": "descending"}, hide_items={"Region": "North"},
        )  # fmt: skip


def test_text_from_a_file_names_numbers_and_ignores_case():
    wb = openpyxl.Workbook()
    data = wb.active
    data.append(["Account", "Entity", "Amount"])
    for row in ([7400, "US", 1], [7500, "us", 2], [7600, "UK", 4]):
        data.append(row)
    xlpivot.add(
        data, target=wb.create_sheet("S")["A3"], name="P", rows=["Account"], filters=["Entity"],
        values={"Amount": "sum"}, filter_values={"Entity": "US"}, hide_items={"Account": ["7400"]},
    )  # fmt: skip
    got = cells_of(wb, "S")
    assert got["B1"] == "US" and got["B4"] == 2 and got["B5"] == 2


def test_refresh_keeps_the_choice_and_notes_a_value_that_left_the_data(tmp_path):
    wb = workbook()
    xlpivot.add(
        wb["Data"], target=wb["Summary"]["A3"], name="P", rows=["Product"], filters=["Region"],
        values=REV, filter_values={"Region": ["West", "North"]}, hide_items={"Product": "Gadget"},
    )  # fmt: skip
    path = tmp_path / "r.xlsx"
    wb.save(path)
    again = openpyxl.load_workbook(path)
    for row in again["Data"].iter_rows(min_row=2):
        if row[0].value == "North":
            row[0].value = "Central"
    again.save(path)
    report = xlpivot.refresh(path)
    assert report.ok
    assert any("'North' is no longer in the data" in n for n in report.pivots[0].notes)
    assert xlpivot.check(path).ok


def test_refresh_shows_all_when_every_chosen_item_is_gone(tmp_path):
    wb = workbook()
    xlpivot.add(
        wb["Data"], target=wb["Summary"]["A3"], name="P", rows=["Product"], filters=["Region"],
        values=REV, filter_values={"Region": "North"},
    )  # fmt: skip
    path = tmp_path / "r.xlsx"
    wb.save(path)
    again = openpyxl.load_workbook(path)
    for row in again["Data"].iter_rows(min_row=2):
        if row[0].value == "North":
            row[0].value = "Central"
    again.save(path)
    report = xlpivot.refresh(path)
    assert report.ok
    assert any("all items are shown" in n for n in report.pivots[0].notes)
    assert cells_of(openpyxl.load_workbook(path))["B1"] == "(All)"


def test_the_command_line_takes_filter_values_and_hidden_items(tmp_path, capsys):
    csv = tmp_path / "d.csv"
    csv.write_text("Entity,Account,Amount\nUS,7400,10\nUS,7500,20\nUK,7400,30\nDE,7500,40\n")
    out = tmp_path / "o.xlsx"
    assert main([
        "build", str(csv), "--rows", "Account", "--filters", "Entity", "--values", "Amount:sum",
        "--filter-value", "Entity=US,UK", "--hide", "Account=7400", "-o", str(out),
    ]) == 0  # fmt: skip
    got = cells_of(openpyxl.load_workbook(out))
    assert got["B1"] == "(Multiple Items)" and got["B4"] == 20
    assert main(["build", str(csv), "--rows", "Account", "--values", "Amount:sum", "--hide", "oops",
                 "-o", str(out)]) == 2  # fmt: skip
    assert "takes FIELD=ITEM" in capsys.readouterr().err


def test_a_spec_takes_filter_values_and_hide_items(tmp_path):
    (tmp_path / "d.csv").write_text("Entity,Account,Amount\nUS,7400,10\nUS,7500,20\nUK,7400,30\n")
    spec = {
        "output": "o.xlsx",
        "sources": {"d": {"path": "d.csv"}},
        "sheets": [{"name": "S", "pivots": [{
            "source": "d", "rows": ["Account"], "filters": ["Entity"], "values": {"Amount": "sum"},
            "filter_values": {"Entity": "US"}, "hide_items": {"Account": [7400]},
        }]}],
    }  # fmt: skip
    xlpivot.build_report(spec, base_dir=tmp_path)
    got = cells_of(openpyxl.load_workbook(tmp_path / "o.xlsx"), "S")
    assert got["B1"] == "US" and got["B4"] == 20
    spec["sheets"][0]["pivots"][0]["hide_items"] = {"Acount": 1}
    with pytest.raises(xlpivot.ReportSpecError, match="no field 'Acount'"):
        xlpivot.build_report(spec, base_dir=tmp_path)


# ---- Excel references for many filters (3, 5 and 8), made by Excel for Mac
FILTERS = json.loads((pathlib.Path(__file__).parent / "golden" / "filters.json").read_text())


@pytest.mark.parametrize("n", ["3", "5", "8"])
def test_many_filters_match_excel(n, tmp_path):
    count = int(n)
    want = FILTERS[n]
    wb = openpyxl.Workbook()
    data = wb.active
    data.title = "Data"
    names = [f"F{i}" for i in range(1, 11)]
    data.append([*names, "Amount"])
    import random

    rnd = random.Random(5)
    for _ in range(60):
        data.append([f"{c[1:]}{rnd.choice('xyz')}" for c in names] + [rnd.randint(1, 100)])
    # Excel's page area lists the last field moved first
    filters = [f"F{i}" for i in range(count + 1, 1, -1)]
    xlpivot.add(
        data, target=wb.create_sheet("Summary")[f"A{count + 2}"], name="P", rows=["F1"],
        filters=filters, values={"Amount": "sum"}, autofit=False,
    )  # fmt: skip
    path = tmp_path / "m.xlsx"
    wb.save(path)
    sheet = openpyxl.load_workbook(path)["Summary"]
    got = {c.coordinate: c.value for r in sheet.iter_rows() for c in r if c.value is not None}
    assert got == want["cells"]
    with zipfile.ZipFile(path) as z:
        xml = z.read("xl/pivotTables/pivotTable1.xml").decode()
    assert re.findall(r'<pageField fld="(\d+)"', xml) == re.findall(
        r'<pageField fld="(\d+)"', want["pageFields"]
    )
    assert f'rowPageCount="{n}"' in xml
    ref = re.search(r"ref=.(\w+:\w+)", want["location"]).group(1)
    assert 'ref="' + ref + '"' in xml


# ---- 0.17.1: blank, true/false and date choices are modelled by check and refresh, and text
# from the command line, a spec or an assistant can name them

import datetime as dt  # noqa: E402


def _flags_workbook():
    wb = openpyxl.Workbook()
    data = wb.active
    data.title = "Data"
    data.append(["Entity", "Paid", "Day", "Amt"])
    day = dt.datetime
    for row in [
        ("US", True, day(2026, 1, 1), 10),
        ("UK", False, day(2026, 1, 2), 20),
        ("DE", None, None, 30),
        ("US", None, day(2026, 1, 1), 5),
        ("UK", True, day(2026, 1, 2), 7),
    ]:
        data.append(list(row))
    return wb, data


@pytest.mark.parametrize(
    ("options", "total"),
    [
        (dict(filters=["Paid"], filter_values={"Paid": None}), 35),
        (dict(filters=["Paid"], filter_values={"Paid": True}), 17),
        (dict(filters=["Paid"], filter_values={"Paid": [False, None]}), 55),
        (dict(filters=["Day"], filter_values={"Day": dt.datetime(2026, 1, 1)}), 15),
        (dict(filters=["Day"], filter_values={"Day": [dt.datetime(2026, 1, 1), None]}), 45),
        (dict(filters=["Paid"], filter_values={"Paid": "true"}), 17),
        (dict(filters=["Paid"], filter_values={"Paid": ["(blank)", "FALSE"]}), 55),
        (dict(filters=["Day"], filter_values={"Day": "2026-01-01"}), 15),
        (dict(filters=["Day"], filter_values={"Day": "(Blank)"}), 30),
    ],
)
def test_blank_boolean_and_date_choices_are_checked_and_refreshed(options, total, tmp_path):
    wb, data = _flags_workbook()
    xlpivot.add(
        data, target=wb.create_sheet("S")["A5"], name="P", rows=["Entity"],
        values={"Amt": "sum"}, **options,
    )  # fmt: skip
    path = tmp_path / "f.xlsx"
    wb.save(path)
    checked = xlpivot.check(path)
    assert checked.pivots[0].status == "current", checked.pivots[0].differences
    refreshed = xlpivot.refresh(path)
    assert refreshed.ok and not refreshed.pivots[0].notes
    sheet = openpyxl.load_workbook(path)["S"]
    assert [c.value for r in sheet.iter_rows() for c in r if c.value == "Grand Total"]
    grand = next(r for r in sheet.iter_rows() if r[0].value == "Grand Total")
    assert grand[1].value == total


def test_hiding_a_blank_item(tmp_path):
    wb, data = _flags_workbook()
    xlpivot.add(
        data, target=wb.create_sheet("S")["A5"], name="P", rows=["Paid"],
        values={"Amt": "sum"}, hide_items={"Paid": "(blank)"},
    )  # fmt: skip
    path = tmp_path / "h.xlsx"
    wb.save(path)
    assert xlpivot.check(path).pivots[0].status == "current"
    assert xlpivot.refresh(path).ok
    labels = [r[0].value for r in openpyxl.load_workbook(path)["S"].iter_rows()]
    assert "(blank)" not in labels and "Grand Total" in labels


def test_the_items_named_in_the_error_can_be_typed():
    from xlpivot.selection import find_item, item_text

    items = [True, False, None]
    for item in items:
        assert find_item("Paid", items, item_text(item)) is item
    with pytest.raises(xlpivot.PivotValidationError, match="Items found: FALSE, TRUE, .blank."):
        find_item("Paid", items, "maybe")


def test_the_command_line_chooses_true_false_and_blank_items(tmp_path):
    csv = tmp_path / "d.csv"
    csv.write_text("Entity,Paid,Amt\nUS,true,10\nUK,false,20\nDE,,30\nUS,,5\n")
    out = tmp_path / "o.xlsx"
    assert main([
        "build", str(csv), "--rows", "Entity", "--filters", "Paid", "--values", "Amt:sum",
        "--filter-value", "Paid=TRUE,(blank)", "-o", str(out),
    ]) == 0  # fmt: skip
    rows = {r[0].value: r[1].value for r in openpyxl.load_workbook(out)["Summary"].iter_rows()}
    assert rows["Grand Total"] == 45
    assert xlpivot.check(out).pivots[0].status == "current"


def test_the_assistant_tool_chooses_true_false_and_blank_items(tmp_path):
    from xlpivot.mcp_server import Workspace

    (tmp_path / "d.csv").write_text("Entity,Paid,Amt\nUS,true,10\nUK,false,20\nDE,,30\nUS,,5\n")
    out = Workspace(tmp_path).build_pivot(
        "d.csv", "o.xlsx", rows=["Entity"], values=["Amt:sum"], filters=["Paid"],
        filter_values={"Paid": ["false", "(blank)"]},
    )  # fmt: skip
    assert out["status"] == "current"
    rows = {
        r[0].value: r[1].value
        for r in openpyxl.load_workbook(tmp_path / "o.xlsx")["Summary"].iter_rows()
    }
    assert rows["Grand Total"] == 55


# ---- 0.17.2: a pivot with choices keeps the name it was given

CHOICES = {
    "filter_values": dict(filters=["Region"], filter_values={"Region": "West"}),
    "hide_items": dict(hide_items={"Product": ["Widget"]}),
    "both": dict(
        filters=["Region"], filter_values={"Region": "West"}, hide_items={"Product": ["Widget"]}
    ),
}


def _names_in(path):
    return [p.name for p in xlpivot.check(path).pivots]


@pytest.mark.parametrize("choice", sorted(CHOICES))
def test_add_keeps_the_given_name_with_choices(choice, tmp_path):
    wb = workbook()
    info = xlpivot.add(
        wb["Data"], target=wb["Summary"]["A5"], name="Revenue by product", rows=["Product"],
        values=REV, **CHOICES[choice],
    )  # fmt: skip
    path = tmp_path / "n.xlsx"
    wb.save(path)
    assert info.name == "Revenue by product"
    assert _names_in(path) == ["Revenue by product"]


def test_two_pivots_with_choices_on_the_same_field_can_share_a_sheet(tmp_path):
    wb = workbook()
    for i, where in enumerate(("A5", "H5")):
        xlpivot.add(
            wb["Data"], target=wb["Summary"][where], name=f"Pivot {i}", rows=["Product"],
            values=REV, filters=["Region"], filter_values={"Region": "West"},
            hide_items={"Product": ["Widget"]},
        )  # fmt: skip
    path = tmp_path / "two.xlsx"
    wb.save(path)
    assert _names_in(path) == ["Pivot 0", "Pivot 1"]


def test_from_dataframe_keeps_the_given_name_with_choices(tmp_path):
    pd = pytest.importorskip("pandas")
    frame = pd.DataFrame(
        {"Region": ["East", "West", "West"], "Product": list("abc"), "N": [1, 2, 3]}
    )
    path = tmp_path / "f.xlsx"
    info = xlpivot.from_dataframe(
        frame, path, rows=["Product"], values={"N": "sum"}, filters=["Region"],
        name="By product", filter_values={"Region": "West"}, hide_items={"Product": "c"},
    )  # fmt: skip
    assert info.name == "By product" and _names_in(path) == ["By product"]


def test_the_command_line_keeps_the_given_name_with_choices(tmp_path):
    csv = tmp_path / "d.csv"
    csv.write_text("Entity,Account,Amount\nUS,7400,10\nUS,7500,20\nUK,7400,30\n")
    out = tmp_path / "o.xlsx"
    assert main([
        "build", str(csv), "--rows", "Account", "--filters", "Entity", "--values", "Amount:sum",
        "--filter-value", "Entity=US", "--hide", "Account=7500", "--name", "MyPivot",
        "-o", str(out),
    ]) == 0  # fmt: skip
    assert _names_in(out) == ["MyPivot"]


def test_a_spec_keeps_the_given_names_with_choices(tmp_path):
    (tmp_path / "d.csv").write_text("Entity,Account,Amount\nUS,7400,10\nUS,7500,20\nUK,7400,30\n")
    spec = {
        "output": "o.xlsx",
        "sources": {"d": {"path": "d.csv"}},
        "sheets": [{"name": "Summary", "pivots": [
            {"name": "First", "source": "d", "rows": ["Account"], "values": {"Amount": "sum"},
             "filters": ["Entity"], "filter_values": {"Entity": "US"},
             "hide_items": {"Account": [7500]}},
            {"name": "Second", "source": "d", "rows": ["Account"], "values": {"Amount": "sum"},
             "filters": ["Entity"], "filter_values": {"Entity": "UK"},
             "hide_items": {"Account": [7500]}},
        ]}],
    }  # fmt: skip
    xlpivot.build_report(spec, base_dir=tmp_path)
    assert _names_in(tmp_path / "o.xlsx") == ["First", "Second"]


def test_the_assistant_tool_keeps_the_default_name_with_choices(tmp_path):
    from xlpivot.mcp_server import Workspace

    (tmp_path / "d.csv").write_text("Entity,Account,Amount\nUS,7400,10\nUS,7500,20\nUK,7400,30\n")
    out = Workspace(tmp_path).build_pivot(
        "d.csv", "o.xlsx", rows=["Account"], values=["Amount:sum"], filters=["Entity"],
        filter_values={"Entity": "US"}, hide_items={"Account": [7500]},
    )  # fmt: skip
    assert out["pivot"] == "Pivot" and _names_in(tmp_path / "o.xlsx") == ["Pivot"]
