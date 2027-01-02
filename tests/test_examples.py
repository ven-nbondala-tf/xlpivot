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


@pytest.mark.parametrize(
    ("spec", "pivots", "slicers"),
    [("finance-dashboard.yml", 5, 2), ("cost-dashboard.yml", 5, 2)],
)
def test_dashboard_example_builds_and_every_pivot_is_current(spec, pivots, slicers, tmp_path):
    import shutil
    import zipfile

    pytest.importorskip("yaml")
    folder = tmp_path / "dashboards"
    shutil.copytree(EXAMPLES / "dashboards", folder, ignore=shutil.ignore_patterns("*.xlsx"))
    info = xlpivot.build_report(folder / spec)
    report = xlpivot.check(info.out)
    assert len(report.pivots) == pivots
    assert report.ok, str(report)
    with zipfile.ZipFile(info.out) as z:
        assert sum(n.startswith("xl/slicerCaches/") for n in z.namelist()) == slicers


@pytest.mark.parametrize("name", ["finance-dashboard.xlsx", "cost-dashboard.xlsx"])
def test_committed_dashboards_are_current_builds(name):
    """The files people download first must pass check and carry the chart and slicer counts."""
    import zipfile

    path = EXAMPLES / "dashboards" / name
    report = xlpivot.check(path)
    assert report.ok and not report.warnings, str(report)
    with zipfile.ZipFile(path) as z:
        assert b"charts=4;slicers=2" in z.read("docProps/custom.xml")
