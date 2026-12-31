"""Polars and Spark frames, the dtype round trips, and the Excel row limit."""

import datetime as dt
import decimal

import openpyxl
import pytest

import xlpivot
from xlpivot import PivotValidationError
from xlpivot.cli import main

LIMIT = 1_048_575


def types(path):
    data = openpyxl.load_workbook(path)["Data"]
    return [[c.value for c in row] for row in data.iter_rows()], data


def test_polars_keeps_decimals_dates_timestamps_booleans_and_nulls(tmp_path):
    pl = pytest.importorskip("polars")
    frame = pl.DataFrame(
        {
            "Region": ["East", "West", "East", None],
            "Amount": pl.Series(
                [decimal.Decimal("10.25"), decimal.Decimal("20.50"), None, decimal.Decimal("1.10")],
                dtype=pl.Decimal(10, 2),
            ),
            "Day": [dt.date(2026, 1, 5), dt.date(2026, 2, 6), None, dt.date(2026, 3, 7)],
            "Stamp": [dt.datetime(2026, 1, 5, 9, 30), None, None, dt.datetime(2026, 1, 6)],
            "Paid": [True, False, None, True],
            "Units": [1, 2, 3, None],
        }
    )
    out = tmp_path / "p.xlsx"
    info = xlpivot.from_dataframe(frame, out, rows=["Region"], values={"Amount": "sum"})
    assert xlpivot.check(out).ok and info.sheet == "Summary"
    rows, data = types(out)
    assert rows[1] == [
        "East",
        10.25,
        dt.datetime(2026, 1, 5),
        dt.datetime(2026, 1, 5, 9, 30),
        True,
        1,
    ]
    assert rows[3][1:] == [None, None, None, None, 3]  # nulls become empty cells
    assert data["C2"].number_format == "yyyy-mm-dd"  # a date column without times
    assert data["D2"].number_format != "yyyy-mm-dd"  # a column with times keeps full dates
    assert rows[4][0] is None


def test_polars_over_the_row_limit_is_refused(tmp_path):
    pl = pytest.importorskip("polars")
    frame = pl.DataFrame({"a": pl.int_range(0, LIMIT + 1, eager=True), "b": 1})
    with pytest.raises(PivotValidationError, match="1,048,575 data rows, found 1,048,576"):
        xlpivot.from_dataframe(frame, tmp_path / "x.xlsx", rows=["a"], values={"b": "sum"})


class FakeSparkFrame:
    """Looks like a pyspark DataFrame to xlpivot, and fails the test if a huge one is collected."""

    __module__ = "pyspark.sql.dataframe"

    def __init__(self, columns, rows, total=None):
        self.columns = columns
        self._rows = rows
        self._total = len(rows) if total is None else total
        self.collected = False

    def limit(self, n):
        return FakeSparkFrame(self.columns, [], total=min(self._total, n))

    def count(self):
        return self._total

    def collect(self):
        self.collected = True
        return [tuple(r) for r in self._rows]


def test_from_spark_collects_rows_and_keeps_types(tmp_path):
    frame = FakeSparkFrame(
        ["region", "amount", "day", "stamp"],
        [
            ("East", decimal.Decimal("10.25"), dt.date(2026, 1, 5), dt.datetime(2026, 1, 5, 9, 30)),
            ("West", decimal.Decimal("20.50"), dt.date(2026, 2, 6), dt.datetime(2026, 2, 6, 10, 0)),
        ],
    )
    out = tmp_path / "s.xlsx"
    xlpivot.from_spark(frame, out, rows=["region"], values={"amount": "sum"})
    assert xlpivot.check(out).ok
    rows, data = types(out)
    assert rows[1] == ["East", 10.25, dt.datetime(2026, 1, 5), dt.datetime(2026, 1, 5, 9, 30)]
    assert frame.collected is True
    assert data["C2"].number_format == "yyyy-mm-dd"


def test_from_spark_refuses_a_huge_table_before_collecting_it(tmp_path):
    frame = FakeSparkFrame(["a", "b"], [], total=50_000_000)
    with pytest.raises(PivotValidationError, match="Filter or pre-aggregate the table in Spark"):
        xlpivot.from_spark(frame, tmp_path / "x.xlsx", rows=["a"], values={"b": "sum"})
    assert not (tmp_path / "x.xlsx").exists()


def test_from_spark_accepts_exactly_the_limit_and_refuses_one_more(tmp_path):
    ok = FakeSparkFrame(["a", "b"], [("x", 1)], total=LIMIT)
    ok._rows = [("x", 1)]
    # the limit check passes, the (small) collected rows are written
    xlpivot.from_spark(ok, tmp_path / "ok.xlsx", rows=["a"], values={"b": "sum"})
    over = FakeSparkFrame(["a", "b"], [], total=LIMIT + 1)
    with pytest.raises(PivotValidationError, match="more than that"):
        xlpivot.from_spark(over, tmp_path / "over.xlsx", rows=["a"], values={"b": "sum"})


def test_from_spark_refuses_other_objects(tmp_path):
    with pytest.raises(PivotValidationError, match="takes a Spark DataFrame"):
        xlpivot.from_spark([1, 2], tmp_path / "x.xlsx", rows=["a"], values={"b": "sum"})


def test_a_csv_over_the_row_limit_is_refused_while_reading(tmp_path, capsys):
    src = tmp_path / "big.csv"
    with open(src, "w") as f:
        f.write("a,b\n")
        f.write("x,1\n" * (LIMIT + 1))
    code = main(
        ["build", str(src), "--rows", "a", "--values", "b:sum", "-o", str(tmp_path / "o.xlsx")]
    )
    assert code == 2 and "more than that" in capsys.readouterr().err


def test_a_parquet_file_over_the_row_limit_is_refused_from_its_footer(tmp_path, capsys):
    pa = pytest.importorskip("pyarrow")
    pq = pytest.importorskip("pyarrow.parquet")
    pq.write_table(
        pa.table({"a": ["x"] * (LIMIT + 1), "b": [1] * (LIMIT + 1)}), tmp_path / "big.parquet"
    )
    code = main(
        [
            "build",
            str(tmp_path / "big.parquet"),
            "--rows",
            "a",
            "--values",
            "b:sum",
            "-o",
            str(tmp_path / "o.xlsx"),
        ]
    )
    assert code == 2 and "found 1,048,576" in capsys.readouterr().err


def test_parquet_without_pyarrow_says_how_to_install_it(tmp_path, capsys, monkeypatch):
    import sys

    (tmp_path / "t.parquet").write_bytes(b"PAR1")
    monkeypatch.setitem(sys.modules, "pyarrow", None)
    monkeypatch.setitem(sys.modules, "pyarrow.parquet", None)
    code = main(
        [
            "build",
            str(tmp_path / "t.parquet"),
            "--rows",
            "a",
            "--values",
            "b:sum",
            "-o",
            str(tmp_path / "o.xlsx"),
        ]
    )
    assert code == 2 and "xlpivot[parquet]" in capsys.readouterr().err
