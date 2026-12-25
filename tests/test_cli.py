"""The xlpivot command."""

import json
import runpy
import subprocess
import sys

import openpyxl
import pytest
from helpers import workbook

import xlpivot
from xlpivot.cli import main

NEW = [["Overseas", "Q1", "Online", "Widget", 55, 5]]


def make(tmp_path, name="a.xlsx"):
    wb = workbook()
    xlpivot.add(
        wb["Data"], target=wb["Summary"]["A3"], name="P", rows=["Region"], values={"Revenue": "sum"}
    )
    path = tmp_path / name
    wb.save(path)
    return path


def grow(path, rows=NEW):
    wb = openpyxl.load_workbook(path)
    for r in rows:
        wb["Data"].append(r)
    wb.save(path)


def stale(tmp_path, name="s.xlsx"):
    path = make(tmp_path, name)
    wb = openpyxl.load_workbook(path)
    wb["Data"]["E2"] = 99999
    wb.save(path)
    return path


def test_check_a_current_file_exits_0(tmp_path, capsys):
    assert main(["check", str(make(tmp_path))]) == 0
    assert "current" in capsys.readouterr().out


def test_check_a_stale_file_exits_1(tmp_path, capsys):
    assert main(["check", str(stale(tmp_path))]) == 1
    assert "stale" in capsys.readouterr().out


def test_check_several_files_exits_with_the_worst_result(tmp_path):
    assert main(["check", str(make(tmp_path)), str(stale(tmp_path))]) == 1


def test_a_missing_file_is_exit_2_and_does_not_stop_the_others(tmp_path, capsys):
    code = main(["check", str(tmp_path / "nope.xlsx"), str(make(tmp_path))])
    out = capsys.readouterr()
    assert code == 2
    assert "file not found" in out.err and "current" in out.out


def test_a_file_that_is_not_a_workbook_is_exit_2(tmp_path, capsys):
    path = tmp_path / "x.xlsx"
    path.write_text("not a zip")
    assert main(["check", str(path)]) == 2
    assert "not an Excel workbook" in capsys.readouterr().err


def test_check_json(tmp_path, capsys):
    assert main(["check", "--json", str(stale(tmp_path))]) == 1
    data = json.loads(capsys.readouterr().out)
    assert data["ok"] is False
    pivot = data["files"][0]["pivots"][0]
    assert pivot["status"] == "stale" and pivot["differences"] and pivot["name"] == "P"


def test_check_json_reports_errors_in_the_json(tmp_path, capsys):
    assert main(["check", "--json", str(tmp_path / "nope.xlsx")]) == 2
    data = json.loads(capsys.readouterr().out)
    assert data["files"][0]["error"].startswith("file not found")


def test_refresh_rewrites_the_file_and_exits_0(tmp_path, capsys):
    path = make(tmp_path)
    grow(path)
    assert main(["refresh", str(path)]) == 0
    assert "refreshed" in capsys.readouterr().out
    assert xlpivot.check(path).pivots[0].source == "Data!A1:F14"


def test_refresh_out_leaves_the_original(tmp_path):
    path = make(tmp_path)
    grow(path)
    original = path.read_bytes()
    out = tmp_path / "out.xlsx"
    assert main(["refresh", str(path), "--out", str(out)]) == 0
    assert path.read_bytes() == original and xlpivot.check(out).ok


def test_refresh_no_extend_keeps_the_range(tmp_path):
    path = make(tmp_path)
    grow(path)
    assert main(["refresh", str(path), "--no-extend"]) == 0
    assert xlpivot.check(path).pivots[0].source == "Data!A1:F13"


def test_refresh_exits_1_when_a_pivot_is_not_refreshed(tmp_path, capsys):
    path = make(tmp_path)
    wb = openpyxl.load_workbook(path)
    wb["Summary"]["A9"] = "notes"
    wb.save(path)
    grow(path, [["Overseas", "Q1", "Online", "Widget", 5, 1], ["Asia", "Q1", "Store", "Cog", 4, 1]])
    assert main(["refresh", str(path), "--json"]) == 1
    data = json.loads(capsys.readouterr().out)
    assert data["ok"] is False and data["pivots"][0]["status"] == "not refreshed"
    assert "A9" in " ".join(data["pivots"][0]["notes"])


def test_refresh_of_a_refused_file_is_exit_2(tmp_path, capsys):
    path = make(tmp_path)
    wb = openpyxl.load_workbook(path)
    wb["Summary"]["H1"] = "=1+1"
    wb.save(path)
    assert main(["refresh", str(path)]) == 2
    assert "formulas" in capsys.readouterr().err
    assert main(["refresh", str(path), "--json"]) == 2
    assert json.loads(capsys.readouterr().out)["ok"] is False


def test_an_unexpected_failure_is_exit_2_not_1(tmp_path, monkeypatch, capsys):
    import xlpivot.cli as cli

    def boom(path):
        raise RuntimeError("boom")

    monkeypatch.setattr(cli, "check", boom)
    assert main(["check", str(make(tmp_path))]) == 2
    assert "unexpected RuntimeError: boom" in capsys.readouterr().err


def test_a_file_without_pivots_is_ok(tmp_path):
    path = tmp_path / "plain.xlsx"
    workbook().save(path)
    assert main(["check", str(path)]) == 0
    assert main(["refresh", str(path)]) == 0


def test_options_errors_are_exit_2(capsys):
    with pytest.raises(SystemExit) as err:
        main(["refresh"])
    assert err.value.code == 2
    with pytest.raises(SystemExit) as err:
        main([])
    assert err.value.code == 2


def test_version(capsys):
    with pytest.raises(SystemExit) as err:
        main(["--version"])
    assert err.value.code == 0
    assert f"xlpivot {xlpivot.__version__}" in capsys.readouterr().out


def test_python_dash_m_runs_the_same_command(tmp_path, monkeypatch, capsys):
    monkeypatch.setattr(sys, "argv", ["xlpivot", "check", str(make(tmp_path))])
    with pytest.raises(SystemExit) as err:
        runpy.run_module("xlpivot", run_name="__main__")
    assert err.value.code == 0


def test_a_real_process_returns_the_exit_code(tmp_path):
    result = subprocess.run(
        [sys.executable, "-m", "xlpivot", "check", str(stale(tmp_path))],
        capture_output=True,
        text=True,
    )
    assert result.returncode == 1 and "stale" in result.stdout
