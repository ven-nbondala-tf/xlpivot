"""``xlpivot build``: every option, the exit codes, and the files it reads."""

import datetime as dt
import decimal
import json

import openpyxl
import pytest

import xlpivot
from xlpivot.cli import main

CSV = (
    "Region,Quarter,Date,Revenue,Units,Code,Paid\n"
    "East,Q1,2026-01-05,100,3,007,true\n"
    "West,Q1,2026-02-10,250.5,4,008,false\n"
    "East,Q2,2026-04-01,120,2,009,true\n"
    "North,Q2,2026-05-20,,5,010,true\n"
    "West,Q2,2026-07-02,80,1,011,false\n"
)


@pytest.fixture
def csv(tmp_path):
    path = tmp_path / "sales.csv"
    path.write_text(CSV)
    return path


def build(tmp_path, *args):
    out = tmp_path / "out.xlsx"
    code = main(["build", *args, "-o", str(out)])
    return code, out


def test_a_basic_build_writes_data_and_a_current_pivot(csv, tmp_path, capsys):
    code, out = build(
        tmp_path, str(csv), "--rows", "Region", "--columns", "Quarter",
        "--values", "Revenue:sum:currency,Units:count",
    )  # fmt: skip
    assert code == 0
    assert xlpivot.check(out).ok
    wb = openpyxl.load_workbook(out)
    assert wb.sheetnames == ["Data", "Summary"]
    assert "current" in capsys.readouterr().out


def test_csv_types_numbers_booleans_and_codes_with_leading_zeros(csv, tmp_path):
    code, out = build(tmp_path, str(csv), "--rows", "Region", "--values", "Revenue:sum")
    data = openpyxl.load_workbook(out)["Data"]
    assert [c.value for c in data[2]] == ["East", "Q1", "2026-01-05", 100, 3, "007", True]
    assert data["D3"].value == 250.5 and data["D5"].value is None  # a blank stays empty


def test_parse_dates_makes_real_dates_that_can_be_grouped(csv, tmp_path):
    code, out = build(
        tmp_path, str(csv), "--parse-dates", "Date", "--rows", "Date",
        "--group-dates", "Date:years,months", "--values", "Revenue:sum",
    )  # fmt: skip
    assert code == 0
    cell = openpyxl.load_workbook(out)["Data"]["C2"]
    assert cell.value == dt.datetime(2026, 1, 5)
    assert cell.number_format == "yyyy-mm-dd"
    assert xlpivot.check(out).ok


def test_a_bad_date_is_refused_with_the_value(csv, tmp_path, capsys):
    code, _ = build(tmp_path, str(csv), "--parse-dates", "Region", "--rows", "Region",
                    "--values", "Revenue:sum")  # fmt: skip
    assert code == 2
    assert "'East'" in capsys.readouterr().err


@pytest.mark.parametrize(
    "args",
    [
        ["--layout", "outline"],
        ["--layout", "tabular"],
        ["--layout", "classic"],
        ["--sort", "Region:desc"],
        ["--sort-by-value", "Quarter:desc"],
        ["--show-as", "Revenue:percent_of_total"],
        ["--show-as", "Revenue:percent_of_column"],
        ["--no-subtotals"],
        ["--no-subtotals", "Region"],
        ["--no-grand-total-row"],
        ["--no-grand-total-column"],
        ["--refresh-on-open"],
        ["--name", "ByRegion"],
        ["--filters", "Paid"],
        ["--values-on-rows", "--layout", "outline"],
        ["--repeat-item-labels", "--layout", "tabular"],
        ["--subtotal-position", "top", "--layout", "outline"],
        ["--style", "PivotStyleMedium9"],
        ["--currency-symbol", "EUR "],
        ["--row-header-caption", "Area"],
        ["--target", "C4"],
        ["--data-sheet", "Raw", "--pivot-sheet", "Report"],
    ],
    ids=lambda a: " ".join(a),
)
def test_every_option_builds_a_current_pivot(csv, tmp_path, args):
    base = ["--rows", "Region", "--columns", "Quarter", "--values", "Revenue:sum,Units:sum"]
    if "--sort-by-value" in args:
        base = ["--rows", "Quarter", "--values", "Revenue:sum"]
    elif "--show-as" in args:
        base = ["--rows", "Region", "--columns", "Quarter", "--values", "Revenue:sum"]
    code, out = build(tmp_path, str(csv), *base, *args)
    assert code == 0, args
    assert xlpivot.check(out).ok


def test_a_value_with_a_comma_in_its_format_uses_the_repeated_option(csv, tmp_path):
    code, out = build(tmp_path, str(csv), "--rows", "Region", "--value", "Revenue:sum:#,##0.0")
    assert code == 0
    assert any(
        "#,##0.0" in c.number_format
        for r in openpyxl.load_workbook(out)["Summary"].iter_rows()
        for c in r
    )


def test_json_output(csv, tmp_path, capsys):
    code, out = build(tmp_path, str(csv), "--rows", "Region", "--values", "Revenue:sum", "--json")
    report = json.loads(capsys.readouterr().out)
    assert (
        code == 0
        and report["ok"]
        and report["rows"] == 5
        and report["pivots"][0]["status"] == "current"
    )


@pytest.mark.parametrize(
    ("args", "text"),
    [
        (["--rows", "Nope", "--values", "Revenue:sum"], "no field 'Nope'"),
        (["--rows", "Region"], "at least one value field"),
        (["--rows", "Region", "--values", "Revenue:total"], "total"),
        (
            ["--rows", "Region", "--values", "Revenue:sum", "--sort", "Region:sideways"],
            "--sort takes",
        ),
        (
            ["--rows", "Region", "--values", "Revenue:sum", "--group-dates", "Date"],
            "--group-dates takes",
        ),
        (["--rows", "Region", "--values", "Revenue:sum", "--parse-dates", "Nope"], "not a column"),
        (["--rows", "Region", "--values", "Revenue:sum", "--sheet", "X"], "--sheet applies"),
    ],
)
def test_bad_requests_exit_2_and_write_nothing(csv, tmp_path, capsys, args, text):
    code, out = build(tmp_path, str(csv), *args)
    assert code == 2
    assert text in capsys.readouterr().err
    assert not out.exists()


def test_a_missing_or_unknown_source(tmp_path, capsys):
    assert build(tmp_path, str(tmp_path / "nope.csv"), "--rows", "A", "--values", "B:sum")[0] == 2
    (tmp_path / "x.txt").write_text("a")
    assert build(tmp_path, str(tmp_path / "x.txt"), "--rows", "A", "--values", "B:sum")[0] == 2
    assert ".csv, .parquet or .xlsx" in capsys.readouterr().err


def test_an_existing_output_file_is_replaced(csv, tmp_path):
    out = tmp_path / "out.xlsx"
    out.write_text("old")
    assert (
        main(["build", str(csv), "--rows", "Region", "--values", "Revenue:sum", "-o", str(out)])
        == 0
    )
    assert xlpivot.check(out).ok


def test_an_xlsx_source_with_a_sheet_option(csv, tmp_path):
    wb = openpyxl.Workbook()
    wb.active.title = "Notes"
    sheet = wb.create_sheet("Orders")
    sheet.append(["Region", "Revenue"])
    for r, v in (("East", 1), ("West", 2), ("East", 3)):
        sheet.append([r, v])
    sheet.append([None, None])  # an empty row is skipped
    sheet["D1"] = None
    src = tmp_path / "orders.xlsx"
    wb.save(src)
    code, out = build(
        tmp_path, str(src), "--sheet", "Orders", "--rows", "Region", "--values", "Revenue:sum"
    )
    assert code == 0 and xlpivot.check(out).ok
    assert (
        build(
            tmp_path, str(src), "--sheet", "Missing", "--rows", "Region", "--values", "Revenue:sum"
        )[0]
        == 2
    )


def test_a_parquet_source_keeps_decimals_and_dates(tmp_path):
    pa = pytest.importorskip("pyarrow")
    pq = pytest.importorskip("pyarrow.parquet")
    table = pa.table(
        {
            "Region": ["East", "West", "East"],
            "Amount": pa.array(
                [decimal.Decimal("10.25"), decimal.Decimal("20.50"), None], pa.decimal128(10, 2)
            ),
            "Day": pa.array([dt.date(2026, 1, 5), dt.date(2026, 2, 6), dt.date(2026, 3, 7)]),
            "Stamp": pa.array([dt.datetime(2026, 1, 5, 9, 30)] * 3, pa.timestamp("us")),
        }
    )
    src = tmp_path / "t.parquet"
    pq.write_table(table, src)
    code, out = build(tmp_path, str(src), "--rows", "Region", "--values", "Amount:sum")
    assert code == 0 and xlpivot.check(out).ok
    data = openpyxl.load_workbook(out)["Data"]
    assert data["B2"].value == 10.25 and data["B4"].value is None
    assert data["C2"].value == dt.datetime(2026, 1, 5) and data["D2"].value == dt.datetime(
        2026, 1, 5, 9, 30
    )
    assert data["C2"].number_format == "yyyy-mm-dd"


def test_build_never_replaces_its_own_source(csv, tmp_path, capsys):
    before = csv.read_bytes()
    argv = ["build", str(csv), "--rows", "Region", "--values", "Revenue:sum"]
    assert main([*argv, "-o", str(csv)]) == 2
    assert "ending in .xlsx" in capsys.readouterr().err  # a .csv name is refused first
    assert csv.read_bytes() == before
    book = tmp_path / "orders.xlsx"
    assert main([*argv[:2], "--rows", "Region", "--values", "Revenue:sum", "-o", str(book)]) == 0
    original = book.read_bytes()
    capsys.readouterr()
    # the source is now an .xlsx file: the same path, a different spelling, and a hard link
    code = main(
        ["build", str(book), "--rows", "Region", "--values", "Revenue:sum", "-o", str(book)]
    )
    assert code == 2 and "is the source file" in capsys.readouterr().err
    spelled = str(tmp_path / "." / "orders.xlsx")
    code = main(["build", str(book), "--rows", "Region", "--values", "Revenue:sum", "-o", spelled])
    assert code == 2 and "is the source file" in capsys.readouterr().err
    link = tmp_path / "link.xlsx"
    link.hardlink_to(book)
    code = main(
        ["build", str(book), "--rows", "Region", "--values", "Revenue:sum", "-o", str(link)]
    )
    assert code == 2 and "is the source file" in capsys.readouterr().err
    assert book.read_bytes() == original


@pytest.mark.parametrize("name", ["x.csv", "x.xls", "x", "x.xlsx.txt"])
def test_out_must_end_in_xlsx(csv, tmp_path, capsys, name):
    out = tmp_path / name
    code = main(["build", str(csv), "--rows", "Region", "--values", "Revenue:sum", "-o", str(out)])
    assert code == 2 and "ending in .xlsx" in capsys.readouterr().err
    assert not out.exists()


def test_replacing_another_file_is_announced(csv, tmp_path, capsys):
    out = tmp_path / "report.xlsx"
    argv = ["build", str(csv), "--rows", "Region", "--values", "Revenue:sum", "-o", str(out)]
    assert main(argv) == 0
    assert "Replaced" not in capsys.readouterr().out
    assert main(argv) == 0
    assert f"Replaced {out}." in capsys.readouterr().out
    assert main([*argv, "--json"]) == 0
    assert json.loads(capsys.readouterr().out)["replaced"] is True
    out.unlink()
    assert main([*argv, "--json"]) == 0
    assert json.loads(capsys.readouterr().out)["replaced"] is False


def test_spec_o_must_be_xlsx_too(tmp_path, capsys):
    (tmp_path / "sales.csv").write_text(CSV)
    spec = tmp_path / "r.yml"
    spec.write_text(
        "output: o.xlsx\nsources:\n  s: {path: sales.csv}\nsheets:\n  - name: A\n    pivots:\n"
        "      - source: s\n        rows: [Region]\n        values: {Revenue: sum}\n"
    )
    assert main(["build", str(spec), "-o", str(tmp_path / "bad.csv")]) == 2
    assert "ending in .xlsx" in capsys.readouterr().err
    assert not (tmp_path / "bad.csv").exists()


def test_an_all_empty_csv_row_says_how_to_fix_it(tmp_path, capsys):
    path = tmp_path / "gaps.csv"
    path.write_text("Region,Revenue\nEast,1\n,\nWest,2\n")
    code = main(
        [
            "build",
            str(path),
            "--rows",
            "Region",
            "--values",
            "Revenue:sum",
            "-o",
            str(tmp_path / "g.xlsx"),
        ]
    )
    assert code == 2
    err = capsys.readouterr().err
    assert (
        "Row 2 of the data has no value in any column" in err and "delete them from the file" in err
    )
