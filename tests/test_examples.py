"""The examples in examples/ run as written and produce current pivots."""

import runpy
from pathlib import Path

import pytest

import xlpivot

EXAMPLES = Path(__file__).resolve().parent.parent / "examples"


@pytest.mark.parametrize(
    ("script", "output", "pivots"),
    [
        ("sales_report_from_dataframe.py", "sales_report.xlsx", 1),
        ("several_pivots_one_source.py", "several_pivots.xlsx", 4),
        ("excel_table_source.py", "table_source.xlsx", 1),
    ],
)
def test_example_runs(script, output, pivots, tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    runpy.run_path(str(EXAMPLES / script))
    report = xlpivot.check(tmp_path / output)
    assert len(report.pivots) == pivots
    assert report.ok
    assert "current" in capsys.readouterr().out
