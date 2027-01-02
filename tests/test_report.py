"""Reports from a spec file: the examples, the errors with their lines, and the CLI."""

import json
import pathlib
import shutil

import openpyxl
import pytest

import xlpivot
from xlpivot.cli import main

EXAMPLES = pathlib.Path(__file__).resolve().parent.parent / "examples" / "reports"
pytestmark = pytest.mark.skipif(not EXAMPLES.exists(), reason="examples/ is not in the package")

CSV = "Region,Quarter,Revenue,Units\nEast,Q1,100,3\nWest,Q1,250,4\nEast,Q2,120,2\nNorth,Q2,90,5\n"


@pytest.fixture
def folder(tmp_path):
    (tmp_path / "sales.csv").write_text(CSV)
    return tmp_path


def spec(folder, text):
    path = folder / "report.yml"
    path.write_text(text)
    return path


GOOD = """\
output: out.xlsx
sources:
  sales: {path: sales.csv}
sheets:
  - name: Summary
    title: "Sales"
    pivots:
      - source: sales
        rows: [Region]
        columns: [Quarter]
        values: {Revenue: [sum, currency]}
"""


@pytest.mark.parametrize("name", ["cost-report", "sales-report"])
def test_examples_build_check_and_refresh_unchanged(tmp_path, name):
    work = tmp_path / "w"
    shutil.copytree(EXAMPLES, work)
    info = xlpivot.build_report(work / f"{name}.yml")
    assert len(info.pivots) == 3 and pathlib.Path(info.out) == work / f"{name}.xlsx"
    assert xlpivot.check(info.out).ok
    before = openpyxl.load_workbook(info.out)
    refreshed = xlpivot.refresh(info.out, tmp_path / "again.xlsx")
    assert refreshed.ok
    after = openpyxl.load_workbook(tmp_path / "again.xlsx")
    for ws in before.worksheets:
        a = [[c.value for c in row] for row in ws.iter_rows()]
        b = [[c.value for c in row] for row in after[ws.title].iter_rows()]
        assert a == b, ws.title


def test_the_committed_example_files_are_current():
    for name in ("cost-report", "sales-report"):
        assert xlpivot.check(EXAMPLES / f"{name}.xlsx").ok


def test_sheets_titles_and_data_sheets(folder):
    info = xlpivot.build_report(spec(folder, GOOD))
    wb = openpyxl.load_workbook(info.out)
    assert wb.sheetnames == ["Summary", "sales"]
    assert wb["Summary"]["A1"].value == "Sales"
    assert wb["sales"].max_row == 5 and info.rows == {"sales": 4}
    assert info.pivots[0].name == "Pivot1" and info.pivots[0].location.startswith("A3")


def test_dict_spec_and_out_override(folder):
    data = {
        "output": "x.xlsx",
        "sources": {"s": {"path": "sales.csv"}},
        "sheets": [
            {
                "name": "A",
                "pivots": [{"source": "s", "rows": ["Region"], "values": {"Units": "sum"}}],
            }
        ],
    }
    info = xlpivot.build_report(data, base_dir=folder, out=folder / "y.xlsx")
    assert pathlib.Path(info.out) == folder / "y.xlsx" and (folder / "y.xlsx").exists()
    assert not (folder / "x.xlsx").exists()


def test_values_as_a_list_and_a_field_used_twice(folder):
    text = GOOD.replace(
        "        values: {Revenue: [sum, currency]}",
        "        rows: [Region]\n        values:\n"
        "          - [Revenue, sum]\n          - [Revenue, average]\n"
        "        show_values_as: {'Revenue:sum': percent_of_total}",
    ).replace("        rows: [Region]\n        columns: [Quarter]\n", "")
    info = xlpivot.build_report(spec(folder, text))
    assert xlpivot.check(info.out).ok


def problems(folder, text):
    with pytest.raises(xlpivot.ReportSpecError) as err:
        xlpivot.build_report(spec(folder, text))
    assert not (folder / "out.xlsx").exists(), "nothing is written on an error"
    return str(err.value)


def test_unknown_field_names_path_line_fields_and_a_suggestion(folder):
    msg = problems(folder, GOOD.replace("Revenue: [sum", "Revenu: [sum"))
    assert "sheets[0].pivots[0].values (line 11)" in msg
    assert "the source 'sales' has no field 'Revenu'" in msg
    assert "Fields found: Region, Quarter, Revenue, Units" in msg
    assert "Did you mean 'Revenue'?" in msg


def test_every_problem_is_listed_at_once(folder):
    text = GOOD.replace("rows: [Region]", "rows: [Regoin]").replace("[Quarter]", "[Quarters]")
    msg = problems(folder, text)
    assert msg.startswith("The spec has 2 problems; nothing was written.")
    assert "'Regoin'" in msg and "'Quarters'" in msg


def test_structure_errors(folder):
    assert "unknown key 'sorce'" in problems(folder, GOOD.replace("source: sales", "sorce: sales"))
    assert "Did you mean 'source'?" in problems(
        folder, GOOD.replace("source: sales", "sorce: sales")
    )
    assert "the source 'nope' is not defined" in problems(
        folder, GOOD.replace("source: sales", "source: nope")
    )
    assert "needs values" in problems(
        folder, GOOD.replace("        values: {Revenue: [sum, currency]}\n", "")
    )
    assert "must be a cell" in problems(
        folder, GOOD.replace("      - source: sales", "      - source: sales\n        at: 3A")
    )
    assert "needs output" in problems(folder, GOOD.replace("output: out.xlsx\n", ""))
    assert "ending in .xlsx" in problems(folder, GOOD.replace("out.xlsx", "out.txt"))
    assert "exactly one of path" in problems(
        folder, GOOD.replace("{path: sales.csv}", "{path: sales.csv, table: a.b.c}")
    )
    assert "is also a source name" in problems(folder, GOOD.replace("name: Summary", "name: Sales"))
    assert "must be true or false" in problems(
        folder, GOOD.replace("values:", "refresh_on_open: yes please\n        values:")
    )


def test_yaml_errors_have_lines(folder):
    assert "not valid YAML (line 4)" in problems(
        folder, "output: a.xlsx\nsources:\n  s: [unclosed\n"
    )
    assert "appears twice" in problems(
        folder, GOOD.replace("output: out.xlsx\n", "output: a.xlsx\noutput: b.xlsx\n")
    )
    with pytest.raises(xlpivot.ReportSpecError, match="empty"):
        xlpivot.build_report(spec(folder, ""))


def test_missing_source_file_and_bad_pivot_requests(folder):
    assert "does not exist" in problems(folder, GOOD.replace("sales.csv", "nope.csv"))
    msg = problems(
        folder,
        GOOD.replace(
            "rows: [Region]", "rows: [Region]\n        sort_by_value: {Region: descending}"
        ),
    )
    assert "sheets[0].pivots[0] (line" in msg and "Sorting by value" in msg


def test_overlapping_pivots_and_title_are_refused(folder):
    two = (
        GOOD + "      - source: sales\n        at: B4\n        rows: [Quarter]\n"
        "        values: {Units: sum}\n"
    )
    assert "sheets[0].pivots[1]" in problems(folder, two) and "overlap" in problems(folder, two)
    over_title = GOOD.replace("      - source: sales", "      - source: sales\n        at: A1")
    msg = problems(folder, over_title)
    assert "A1" in msg and "already holds a value" in msg


def test_a_table_source_needs_spark(folder, monkeypatch):
    text = GOOD.replace("{path: sales.csv}", "{table: main.sales.orders}")
    assert "needs Spark" in problems(folder, text)
    heads = ["Region", "Quarter", "Revenue", "Units"]
    monkeypatch.setattr("xlpivot.report._read_table", lambda t: (heads, [["East", "Q1", 1, 2]], []))
    assert xlpivot.build_report(spec(folder, text)).rows == {"sales": 1}


def test_cli_builds_a_spec_and_exits_zero(folder, capsys):
    path = spec(folder, GOOD)
    assert main(["build", str(path)]) == 0
    assert "1 pivot on 1 sheet" in capsys.readouterr().out
    assert main(["build", str(path), "-o", str(folder / "z.xlsx"), "--json"]) == 0
    out = json.loads(capsys.readouterr().out)
    assert out["out"].endswith("z.xlsx") and out["ok"] is True and out["sheets"] == ["Summary"]


def test_cli_errors_exit_two_and_refuse_pivot_options(folder, capsys):
    path = spec(folder, GOOD.replace("[Region]", "[Nope]"))
    assert main(["build", str(path)]) == 2
    assert "has no field 'Nope'" in capsys.readouterr().err
    good = spec(folder, GOOD)
    assert main(["build", str(good), "--rows", "Region"]) == 2
    assert "only -o and --json apply, not --rows" in capsys.readouterr().err
    assert main(["build", str(folder / "sales.csv")]) == 2
    assert "-o/--out is required" in capsys.readouterr().err


def test_filter_cells_of_a_pivot_cannot_land_on_another_pivot(folder):
    text = (
        GOOD.replace("        columns: [Quarter]\n", "")
        + "      - source: sales\n        at: A9\n        filters: [Region, Quarter]\n"
        "        rows: [Units]\n        values: {Revenue: sum}\n"
    )
    assert "sheets[0].pivots[1]" in problems(folder, text)


def test_yaml_aliases_are_refused(folder):
    text = GOOD.replace("columns: [Quarter]", "columns: &q [Quarter]").replace(
        "values:", "filters: *q\n        values:"
    )
    msg = problems(folder, text)
    assert "anchors, aliases and merge keys" in msg and "line" in msg


def test_paths_must_stay_inside_the_specs_folder(folder, tmp_path_factory):
    outside = tmp_path_factory.mktemp("outside")
    (outside / "data.csv").write_text(CSV)
    sub = folder / "specs"
    sub.mkdir()
    (sub / "report.yml").write_text(GOOD.replace("sales.csv", "../sales.csv"))
    with pytest.raises(xlpivot.ReportSpecError, match="outside the folder of the spec"):
        xlpivot.build_report(sub / "report.yml")
    absolute = GOOD.replace("sales.csv", str(outside / "data.csv"))
    assert "outside the folder" in problems(folder, absolute)
    assert "outside the folder" in problems(folder, GOOD.replace("out.xlsx", "../out.xlsx"))
    link = folder / "link.csv"
    link.symlink_to(outside / "data.csv")
    assert "outside the folder" in problems(folder, GOOD.replace("sales.csv", "link.csv"))
    # opt in, and a caller's own out= is always trusted
    info = xlpivot.build_report(spec(folder, absolute), allow_outside_base=True)
    assert xlpivot.check(info.out).ok
    trusted = xlpivot.build_report(spec(folder, GOOD), out=outside / "o.xlsx")
    assert pathlib.Path(trusted.out) == outside / "o.xlsx"


def test_cli_allow_outside_base(folder, tmp_path_factory, capsys):
    outside = tmp_path_factory.mktemp("elsewhere")
    (outside / "data.csv").write_text(CSV)
    path = spec(folder, GOOD.replace("sales.csv", str(outside / "data.csv")))
    assert main(["build", str(path)]) == 2
    assert "outside the folder" in capsys.readouterr().err
    assert main(["build", str(path), "--allow-outside-base"]) == 0


@pytest.mark.parametrize(
    "table",
    ["parquet.`/Volumes/x/y`", "csv.`/etc/passwd`", "a/b", "main.sales.orders.extra", "a..b"],
)
def test_a_table_source_must_be_a_plain_name(folder, table):
    text = GOOD.replace("{path: sales.csv}", "{table: '" + table + "'}")
    msg = problems(folder, text)
    assert "sources.sales" in msg and ("plain table name" in msg or "file format" in msg)


def test_a_merge_key_is_refused_with_a_clear_message(folder):
    text = GOOD.replace(
        "        values: {Revenue: [sum, currency]}",
        "        <<: {values: {Revenue: sum}}",
    )
    msg = problems(folder, text)
    assert "anchors, aliases and merge keys (&, *, <<) are not allowed" in msg
    assert "(line " in msg and "constructor" not in msg


def test_the_output_may_not_be_a_source_file(folder):
    wb = folder / "data.xlsx"
    import openpyxl

    book = openpyxl.Workbook()
    book.active.append(["Region", "Revenue"])
    book.active.append(["East", 1])
    book.save(wb)
    text = (
        "output: data.xlsx\nsources:\n  d: {path: data.xlsx}\nsheets:\n  - name: S\n"
        "    pivots:\n      - source: d\n        rows: [Region]\n        values: {Revenue: sum}\n"
    )
    before = wb.read_bytes()
    with pytest.raises(xlpivot.PivotValidationError, match="also a source file"):
        xlpivot.build_report(spec(folder, text))
    assert wb.read_bytes() == before


def test_spec_structure_errors_that_remain(folder):
    assert "must map each field" in problems(
        folder, GOOD.replace("{Revenue: [sum, currency]}", "5")
    )
    assert "give a function" in problems(folder, GOOD.replace("[sum, currency]", "{a: b}"))
    assert "give [field, function" in problems(
        folder, GOOD.replace("{Revenue: [sum, currency]}", "[[Revenue]]")
    )
    assert "at least one source" in problems(
        folder, GOOD.replace("  sales: {path: sales.csv}", "  {}")
    )
    empty_sheets = "output: o.xlsx\nsources:\n  s: {path: sales.csv}\nsheets: []\n"
    assert "must be a list with at least one sheet" in problems(folder, empty_sheets)
    assert "must be a mapping" in problems(folder, "- a\n- b\n")
    assert "needs exactly one of path" in problems(folder, GOOD.replace("{path: sales.csv}", "{}"))
    assert "sheet and parse_dates apply to files" in problems(
        folder, GOOD.replace("{path: sales.csv}", "{table: a.b.c, sheet: X}")
    )
    assert "must be text" in problems(folder, GOOD.replace('title: "Sales"', "title: 5"))
    assert "must be a list of field names" in problems(folder, GOOD.replace("[Region]", "Region"))
    assert "must be a mapping, for example" in problems(
        folder, GOOD.replace("values:", "sort: [Region]\n        values:")
    )
    assert "must be false or a mapping" in problems(
        folder, GOOD.replace("values:", "subtotals: 3\n        values:")
    )
    assert "must be a cell" in problems(
        folder, GOOD.replace("      - source: sales", "      - source: sales\n        at: 7")
    )
    assert "is used twice" in problems(
        folder,
        GOOD + "  - name: summary\n    pivots:\n      - source: sales\n"
        "        rows: [Region]\n        values: {Units: sum}\n",
    )
    assert "two sources have the same name" in problems(
        folder,
        GOOD.replace(
            "  sales: {path: sales.csv}", "  sales: {path: sales.csv}\n  SALES: {path: sales.csv}"
        ),
    )
    assert "must be text." in problems(
        folder, GOOD.replace("      - source: sales", "      - source: sales\n        name: 5")
    )
    assert "sheet applies to .xlsx files only" in problems(
        folder, GOOD.replace("{path: sales.csv}", "{path: sales.csv, sheet: X}")
    )
    assert "parse_dates applies to .csv files only" in problems(
        folder, GOOD.replace("sales.csv}", "sales.xlsx, parse_dates: [D]}")
    )


def test_a_field_in_a_subtotals_mapping_and_show_as_is_checked(folder):
    assert "has no field 'Nope'" in problems(
        folder, GOOD.replace("values:", "subtotals: {Nope: false}\n        values:")
    )
    assert "has no field 'Nope'" in problems(
        folder, GOOD.replace("values:", "show_values_as: {Nope: percent_of_total}\n        values:")
    )
    assert "Field names are case sensitive" in problems(
        folder, GOOD.replace("[Region]", "[region]")
    )


def test_more_spec_shapes_are_refused(folder):
    assert "must map each field" in problems(
        folder, GOOD.replace("{Revenue: [sum, currency]}", "{5: sum}")
    )
    assert "must map each field" in problems(
        folder, GOOD.replace("{Revenue: [sum, currency]}", "{}")
    )
    assert "must be text, found 5" in problems(
        folder, GOOD.replace("values:", "layout: 5\n        values:")
    )
    assert "source name 'a/b'" in problems(folder, GOOD.replace("sales: {path", "a/b: {path"))
    assert "must be text" in problems(folder, GOOD.replace("{path: sales.csv}", "{path: 5}"))
    assert "sheet name 'a/b'" in problems(folder, GOOD.replace("name: Summary", "name: a/b"))
    assert "sheet name None is missing" in problems(
        folder, GOOD.replace("name: Summary\n    title", "title")
    )
    assert "at least one pivot" in problems(
        folder,
        "output: o.xlsx\nsources:\n  s: {path: sales.csv}\nsheets:\n  - name: A\n    pivots: []\n",
    )
    assert "a sheet must be a mapping" in problems(
        folder, "output: o.xlsx\nsources:\n  s: {path: sales.csv}\nsheets:\n  - 5\n"
    )
    assert "must be a list of field names" in problems(
        folder, GOOD.replace("{path: sales.csv}", "{path: sales.csv, parse_dates: Date}")
    )
    assert "a source must be a mapping" in problems(
        folder, GOOD.replace("{path: sales.csv}", "[x]")
    )


def test_an_unreadable_spec_file_and_a_missing_output_folder(folder):
    with pytest.raises(xlpivot.PivotValidationError, match="could not be read"):
        xlpivot.build_report(folder / "missing.yml")
    with pytest.raises(xlpivot.PivotValidationError, match="output folder .* does not exist"):
        xlpivot.build_report(spec(folder, GOOD), out=folder / "nope" / "x.xlsx")


def test_subtotals_mapping_and_two_row_fields(folder):
    text = (
        GOOD.replace("rows: [Region]", "rows: [Region, Quarter]")
        .replace("        columns: [Quarter]\n", "")
        .replace("values:", "subtotals: {Region: false}\n        values:")
    )
    assert xlpivot.check(xlpivot.build_report(spec(folder, text)).out).ok


def test_table_sources_with_a_stubbed_spark(folder, monkeypatch):
    import sys
    import types

    class Session:
        def __init__(self, frame):
            self.frame = frame

        def table(self, name):
            return self.frame

    from test_sources import FakeSparkFrame

    module = types.ModuleType("pyspark.sql")
    holder = {}
    module.SparkSession = types.SimpleNamespace(getActiveSession=lambda: holder.get("session"))
    monkeypatch.setitem(sys.modules, "pyspark", types.ModuleType("pyspark"))
    monkeypatch.setitem(sys.modules, "pyspark.sql", module)
    text = GOOD.replace("{path: sales.csv}", "{table: main.sales.orders}")
    assert "no active Spark session" in problems(folder, text)
    holder["session"] = Session(
        FakeSparkFrame(["Region", "Quarter", "Revenue", "Units"], [("East", "Q1", 5, 2)])
    )
    assert xlpivot.build_report(spec(folder, text)).rows == {"sales": 1}


# ---- 0.16.0: frames as sources, pivots placed without "at", exact placement messages


def frame_spec(df, pivots, title=None):
    sheet = {"name": "Summary", "pivots": pivots}
    if title:
        sheet["title"] = title
    return {"output": "frames.xlsx", "sources": {"sales": {"frame": df}}, "sheets": [sheet]}


def test_a_dict_spec_takes_a_dataframe_as_a_source(tmp_path):
    pd = pytest.importorskip("pandas")
    df = pd.DataFrame({"Region": ["East", "West", "East"], "Revenue": [1.5, 2.0, 3.0]})
    spec = frame_spec(df, [{"source": "sales", "rows": ["Region"], "values": {"Revenue": "sum"}}])
    info = xlpivot.build_report(spec, base_dir=tmp_path)
    assert info.rows == {"sales": 3}
    ws = openpyxl.load_workbook(tmp_path / "frames.xlsx")
    assert [c.value for c in ws["sales"][1]] == ["Region", "Revenue"]
    assert xlpivot.check(info.out).ok


def test_a_dataframe_source_is_checked_like_a_file(tmp_path):
    pd = pytest.importorskip("pandas")
    df = pd.DataFrame({"Region": ["East"], "Revenue": [1.5]})
    spec = frame_spec(df, [{"source": "sales", "rows": ["Regon"], "values": {"Revenue": "sum"}}])
    with pytest.raises(xlpivot.ReportSpecError, match="no field 'Regon'.*Did you mean 'Region'"):
        xlpivot.build_report(spec, base_dir=tmp_path)
    spec["sources"]["sales"] = {"frame": df, "parse_dates": ["Region"]}
    with pytest.raises(xlpivot.ReportSpecError, match="apply to files"):
        xlpivot.build_report(spec, base_dir=tmp_path)
    spec["sources"]["sales"] = {"frame": df, "path": "x.csv"}
    with pytest.raises(xlpivot.ReportSpecError, match="exactly one of path"):
        xlpivot.build_report(spec, base_dir=tmp_path)


def test_a_dataframe_that_is_not_one_is_refused_with_the_reason(tmp_path):
    spec = frame_spec("not a frame", [])
    with pytest.raises(xlpivot.ReportSpecError, match="must be a DataFrame.*not in a spec file"):
        xlpivot.build_report(spec, base_dir=tmp_path)
    spec["sources"]["sales"]["frame"] = {"a": 1}
    with pytest.raises(xlpivot.PivotError):
        xlpivot.build_report(spec, base_dir=tmp_path)


def test_pivots_without_at_stack_below_each_other(folder):
    pd = pytest.importorskip("pandas")
    df = pd.read_csv(folder / "sales.csv")
    pivots = [
        {"source": "sales", "rows": ["Region"], "values": {"Revenue": "sum"}},
        {
            "source": "sales",
            "rows": ["Quarter"],
            "filters": ["Region"],
            "values": {"Revenue": "sum"},
        },
        {
            "source": "sales",
            "rows": ["Region"],
            "filters": ["Quarter", "Units"],
            "values": {"Revenue": "sum"},
        },
    ]
    info = xlpivot.build_report(frame_spec(df, pivots, title="Sales"), base_dir=folder)
    locations = [p.location for p in info.pivots]
    assert locations[0].startswith("A3")
    rows = [int("".join(c for c in loc.split(":")[0] if c.isdigit())) for loc in locations]
    ends = [int("".join(c for c in loc.split(":")[1] if c.isdigit())) for loc in locations]
    assert rows[1] >= ends[0] + 3 + 2  # two empty rows, then one filter row and one empty row
    assert rows[2] >= ends[1] + 3 + 3
    assert xlpivot.check(info.out).ok


def test_a_first_pivot_with_filters_and_no_at_fits_below_the_title(folder):
    pd = pytest.importorskip("pandas")
    df = pd.read_csv(folder / "sales.csv")
    pivots = [
        {
            "source": "sales",
            "rows": ["Region"],
            "filters": ["Quarter"],
            "values": {"Revenue": "sum"},
        }
    ]
    info = xlpivot.build_report(frame_spec(df, pivots, title="Sales"), base_dir=folder)
    assert info.pivots[0].location.startswith("A5")
    ws = openpyxl.load_workbook(folder / "frames.xlsx")["Summary"]
    assert ws["A1"].value == "Sales" and ws["A3"].value == "Quarter"


def test_a_pivot_at_a_row_that_leaves_no_room_for_the_filters_says_which_row(folder):
    pd = pytest.importorskip("pandas")
    df = pd.read_csv(folder / "sales.csv")
    pivots = [
        {
            "source": "sales",
            "at": "A2",
            "rows": ["Region"],
            "filters": ["Quarter", "Units"],
            "values": {"Revenue": "sum"},
        }
    ]
    with pytest.raises(xlpivot.ReportSpecError) as why:
        xlpivot.build_report(frame_spec(df, pivots), base_dir=folder)
    assert "2 filter fields need 2 rows above the pivot, plus one empty row" in str(why.value)
    assert "row 4 or lower, for example A4. It is in row 2." in str(why.value)


def test_one_filter_message_is_singular():
    wb = openpyxl.Workbook()
    data = wb.active
    data.append(["a", "b", "c"])
    data.append(["x", 1, "y"])
    with pytest.raises(xlpivot.PivotValidationError) as why:
        xlpivot.add(
            data,
            target=wb.create_sheet("S")["A2"],
            rows=["a"],
            filters=["c"],
            values={"b": "sum"},
            name="P",
        )
    assert str(why.value).startswith("1 filter field needs 1 row above the pivot")
    assert "row 3 or lower, for example A3" in str(why.value)


def test_the_public_api_is_the_names_in_all():
    for name in xlpivot.__all__:
        assert hasattr(xlpivot, name), name
    public = {n for n in vars(xlpivot) if not n.startswith("_")}
    modules = {n for n in public if type(vars(xlpivot)[n]).__name__ == "module"}
    assert public - modules <= set(xlpivot.__all__)


def test_a_sheet_title_is_bold_14_point_with_a_taller_row(folder):
    info = xlpivot.build_report(spec(folder, GOOD))
    ws = openpyxl.load_workbook(info.out)["Summary"]
    assert ws["A1"].font.b and ws["A1"].font.sz == 14
    assert ws.row_dimensions[1].height == 22
    assert xlpivot.check(info.out).ok
    # the public autofit leaves the title out when it fits the other cells of column A
    assert "A" not in xlpivot.autofit(ws, "A1:A1")
