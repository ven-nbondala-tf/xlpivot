"""The Windows check tools, tested on any system with pywin32 stubbed.

They run on the Mac and in the Windows VM, so a change to xlpivot's API could break them unseen
until release day. These tests import them and run the parts that need no Excel, and one test
builds a few files the way the release step does.
"""

import importlib.util
import json
import pathlib
import subprocess
import sys
import types
import zipfile

import pytest

import xlpivot

TOOLS = pathlib.Path(__file__).resolve().parent.parent / "tools" / "windows"
pytestmark = pytest.mark.skipif(not TOOLS.exists(), reason="tools/ is not in the source package")


@pytest.fixture(scope="module")
def check():
    stubs = {
        "pythoncom": types.SimpleNamespace(com_error=Exception, CoInitialize=lambda: None),
        "win32com": types.ModuleType("win32com"),
        "win32com.client": types.SimpleNamespace(DispatchEx=lambda name: None),
        "win32process": types.SimpleNamespace(GetWindowThreadProcessId=lambda h: (0, 0)),
    }
    saved = {k: sys.modules.get(k) for k in stubs}
    sys.modules.update(stubs)
    try:
        spec = importlib.util.spec_from_file_location("excel_check", TOOLS / "excel_check.py")
        module = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(module)
        yield module
    finally:
        for key, old in saved.items():
            if old is None:
                sys.modules.pop(key, None)
            else:
                sys.modules[key] = old


@pytest.mark.parametrize(
    ("a", "b", "result"),
    [
        (None, None, True),
        (None, 0, False),
        (1.0, 1, True),
        (1.0, 1.0 + 1e-12, True),
        (1.0, 1.0 + 1e-6, False),
        ("a", "a", True),
        ("a", "A", False),
        ("1", 1, False),
        (True, True, True),
        (True, 1, False),
        (-2146826281, {"error": "#DIV/0!"}, True),
        (-2146826246, {"error": "#DIV/0!"}, False),
        (0.5, {"error": "#DIV/0!"}, False),
        (-2146826281, -2146826281, True),
        (0, 0.0, True),
    ],
)
def test_same(check, a, b, result):
    assert check.same(a, b) is result


def grid(*rows, address="A3:B4", name="P"):
    cells = [list(r) for r in rows]
    return {"sheet": "Summary", "name": name, "address": address, "cells": cells, "body": cells}


def test_compare_finds_changed_cells_and_ranges(check):
    before = [grid(("Region", "Sum"), ("East", 10.0))]
    assert check.compare(before, [grid(("Region", "Sum"), ("East", 10.0))]) == []
    changed = check.compare(before, [grid(("Region", "Sum"), ("East", 11.0))])
    assert changed == ["Summary!P row 2 column 2: 10.0 became 11.0"]
    moved = check.compare(before, [grid(("Region", "Sum"), ("East", 10.0), address="A3:B5")])
    assert "range A3:B4 became A3:B5" in moved[0]
    assert "2 pivots before" in check.compare(before * 2, before)[0]


def test_compare_expected_uses_the_stored_values(check):
    stored = [
        {"sheet": "Summary", "name": "P", "cells": [["East", 10.0], ["West", {"error": "#DIV/0!"}]]}
    ]
    good = [grid(("East", 10.0), ("West", -2146826281), address="A3:B4")]
    assert check.compare_expected(stored, good) == []
    bad = [grid(("East", 99.0), ("West", -2146826281), address="A3:B4")]
    assert check.compare_expected(stored, bad) == [
        "Summary!P row 1 column 2: stored 10.0, Excel has 99.0"
    ]
    short = [grid(("East", 10.0), address="A3:B3")]
    assert "not the size" in check.compare_expected(stored, short)[0]
    other = [grid(("East", 10.0), ("West", -2146826281), name="Q")]
    assert "no pivot of that name" in check.compare_expected(stored, other)[0]
    assert "stores 1 pivots, Excel has 2" in check.compare_expected(stored, good * 2)[0]


def test_compare_expected_ignores_the_filter_cells_above_the_body(check):
    stored = [{"sheet": "Summary", "name": "P", "cells": [["East", 10.0]]}]
    after = [
        {
            "sheet": "Summary",
            "name": "P",
            "address": "A1:B4",
            "cells": [["Paid", "(All)"], [None, None], ["East", 10.0]],
            "body": [["East", 10.0]],
        }
    ]
    assert check.compare_expected(stored, after) == []


def test_package_pivots_reads_every_pivot_location(check, tmp_path):
    import openpyxl
    from helpers import workbook

    wb = workbook()
    xlpivot.add(
        wb["Data"], target=wb["Summary"]["A3"], name="A", rows=["Region"], values={"Revenue": "sum"}
    )
    xlpivot.add(
        wb["Data"], target=wb["Summary"]["F3"], name="B", rows=["Product"], values={"Units": "sum"}
    )
    path = tmp_path / "two.xlsx"
    xlpivot.save(wb, path)
    refs = check.package_pivots(str(path))
    assert len(refs) == 2 and refs[0].startswith("A3:") and refs[1].startswith("F3:")
    assert openpyxl.load_workbook(path)  # still a normal workbook


def test_the_builder_writes_files_expected_values_and_the_controls(tmp_path):
    out = tmp_path / "run"
    done = subprocess.run(
        [sys.executable, str(TOOLS / "build_files.py"), str(out), "--seed", "1", "--random", "5"],
        capture_output=True,
        text=True,
    )
    assert done.returncode == 0, done.stderr[-800:]
    names = {p.name for p in out.glob("*.xlsx")}
    for control in ("control__broken", "control__stale", "control__stale-on-open"):
        assert f"{control}.xlsx" in names
    groups = {n.split("__")[0] for n in names}
    assert {
        "pack",
        "layout",
        "grid",
        "dates",
        "vor",
        "show",
        "random",
        "legacy",
        "control",
    } <= groups
    expected = json.loads((out / "expected.json").read_text())
    assert "layout__L01-outline.xlsx" in expected
    assert not any(k.startswith("legacy__") for k in expected)
    cells = expected["layout__L01-outline.xlsx"][0]["cells"]
    assert cells[0][0] == "Region" and isinstance(cells[1][1], (int, float))
    info = json.loads((out / "build.json").read_text())
    assert info["xlpivot"] == xlpivot.__version__ and info["seed"] == 1
    with zipfile.ZipFile(out / "control__stale-on-open.xlsx") as z:
        assert 'refreshOnLoad="1"' in z.read("xl/pivotCache/pivotCacheDefinition1.xml").decode()


def test_hash_cells_counts_numbers_that_show_as_hashes(check):
    texts = {(1, 1): "Total", (1, 2): "########", (2, 1): "#DIV/0!", (2, 2): "#####"}

    class Body:
        Value2 = (("Total", 5.0), (3, 7))

        def Cells(self, row, column):  # noqa: N802
            return types.SimpleNamespace(Text=texts[(row, column)])

    class Sheet:
        def PivotTables(self, index=None):  # noqa: N802
            if index is None:
                return types.SimpleNamespace(Count=1)
            return types.SimpleNamespace(TableRange1=Body())

    book = types.SimpleNamespace(Worksheets=[Sheet()])
    assert check.hash_cells(book) == 2
    assert check.hash_cells(book, limit=1) == 1


# ---- tools/check_release.py: the tag, the version and the CHANGELOG agree


def _release_tool():
    import importlib.util
    import pathlib

    path = pathlib.Path(__file__).resolve().parent.parent / "tools" / "check_release.py"
    spec = importlib.util.spec_from_file_location("check_release", path)
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


def test_a_release_with_matching_tag_version_and_date_has_no_problems():
    tool = _release_tool()
    log = "# Changelog\n\n## 0.9.1 - 2027-02-03\n\nFixed\n\n## 0.9.0 - 2027-01-01\n"
    assert tool.problems("v0.9.1", "0.9.1", log, "2027-02-03") == []


def test_a_changelog_date_that_is_not_the_tag_date_is_named():
    tool = _release_tool()
    log = "## 0.9.1 - 2027-02-05\n"
    (found,) = tool.problems("v0.9.1", "0.9.1", log, "2027-02-03")
    assert "2027-02-05" in found and "2027-02-03" in found and "Change the heading" in found


def test_a_tag_that_is_not_the_version_and_a_missing_heading_are_named():
    tool = _release_tool()
    found = tool.problems("v0.9.2", "0.9.1", "## 0.9.0 - 2027-01-01\n", "2027-02-03")
    assert len(found) == 2
    assert "v0.9.2" in found[0] and "no heading" in found[1]


def test_release_notes_must_report_both_excel_checks():
    tool = _release_tool()
    good = "11. Windows Excel check: 544 files, all SAME.\n\nExcel for Mac: OPENED 40\n"
    assert tool.notes_problems(good) == []
    assert len(tool.notes_problems("Windows: 544 files, all SAME.\n")) == 1
    assert len(tool.notes_problems("Excel for Mac: OPENED 40\n")) == 1
    bad = "Windows: 544 files SAME\nExcel for Mac: OPENED 39, REPAIRED 1\n"
    assert tool.notes_problems(bad)
