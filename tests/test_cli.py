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
    import zipfile

    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    parts["xl/vbaProject.bin"] = b"macros"
    with zipfile.ZipFile(path, "w") as z:
        for n, d in parts.items():
            z.writestr(n, d)
    assert main(["refresh", str(path)]) == 2
    assert "macros" in capsys.readouterr().err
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


def dated_stale(tmp_path, when=None):
    import datetime as dt

    head = ["Day", "Quarter", "Channel", "Product", "Revenue", "Units"]
    rows = [[dt.datetime(2026, 1, d), "Q1", "Online", "Widget", 10 * d, d] for d in (1, 2, 3)]
    wb = workbook(rows, head)
    xlpivot.add(
        wb["Data"], target=wb["Summary"]["A3"], name="P", rows=["Day"], values={"Revenue": "sum"}
    )
    path = tmp_path / "dates.xlsx"
    wb.save(path)
    wb = openpyxl.load_workbook(path)
    wb["Data"]["A3"] = when or dt.datetime(2026, 1, 9)
    wb.save(path)
    return path


def test_stale_details_show_dates_as_iso_text(tmp_path, capsys):
    import datetime as dt

    path = dated_stale(tmp_path, dt.datetime(2026, 1, 9))
    assert main(["check", str(path)]) == 1
    text = capsys.readouterr().out
    assert "stored 2026-01-0" in text and "2026-01-09" in text and "datetime" not in text
    assert main(["check", "--json", str(path)]) == 1
    data = json.loads(capsys.readouterr().out)
    diffs = " ".join(data["files"][0]["pivots"][0]["differences"])
    assert "2026-01-" in diffs and "datetime" not in diffs


def test_show_formats_dates_with_and_without_a_time():
    import datetime as dt

    from xlpivot.check import _show

    assert _show(dt.datetime(2026, 1, 1)) == "2026-01-01"
    assert _show(dt.datetime(2026, 1, 1, 10, 30)) == "2026-01-01 10:30"
    assert _show(dt.datetime(2026, 1, 1, 10, 30, 5)) == "2026-01-01 10:30:05"
    assert _show(dt.date(2026, 1, 1)) == "2026-01-01"
    assert _show("East") == "'East'" and _show(5) == "5"


def test_the_rows_below_note_names_the_command(tmp_path, capsys):
    path = make(tmp_path)
    grow(path)
    main(["check", str(path)])
    out = capsys.readouterr().out
    assert f"Run `xlpivot refresh {path}` (or xlpivot.refresh in Python) to include it." in out


def test_strict_makes_a_warning_exit_1(tmp_path, capsys):
    path = make(tmp_path)
    grow(path)
    assert main(["check", str(path)]) == 0
    assert main(["check", "--strict", str(path)]) == 1
    capsys.readouterr()
    assert main(["check", "--strict", "--json", str(path)]) == 1
    data = json.loads(capsys.readouterr().out)
    assert data["ok"] is False and data["files"][0]["warnings"]
    assert data["files"][0]["ok"] is False
    assert main(["check", "--strict", str(make(tmp_path, "clean.xlsx"))]) == 0


def test_every_refresh_note_starts_with_a_capital_and_ends_with_a_full_stop(tmp_path):
    import zipfile

    path = make(tmp_path)

    def formatting(parts):
        name = "xl/pivotTables/pivotTable1.xml"
        parts[name] = parts[name].replace(
            b"<pivotTableStyleInfo",
            b'<formats count="1"><format dxfId="0"><pivotArea type="all"/></format></formats>'
            b"<pivotTableStyleInfo",
            1,
        )

    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    formatting(parts)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, data in parts.items():
            z.writestr(n, data)
    notes = xlpivot.refresh(path).pivots[0].notes
    assert notes and all(n[0].isupper() and n.endswith(".") for n in notes)
