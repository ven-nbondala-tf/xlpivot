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
    assert "anchors and aliases" in msg and "line" in msg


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
