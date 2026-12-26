"""Files written by xlpivot 0.6.0 and 0.12.0 keep checking as current after the header change.

0.13.0 writes field names in the header cells of the outline, tabular and classic layouts, where
earlier versions wrote "Row Labels" or left a cell empty. Those captions are cosmetic, so check
accepts both styles, and refresh only rewrites the header cells.
"""

import pathlib
import shutil

import openpyxl
import pytest

import xlpivot
from xlpivot.cli import main

FILES = sorted((pathlib.Path(__file__).parent / "golden" / "legacy").glob("*.xlsx"))


def cells(path):
    ws = openpyxl.load_workbook(path)["Summary"]
    return {c.coordinate: c.value for row in ws.iter_rows() for c in row if c.value is not None}


def test_the_legacy_goldens_exist():
    assert len(FILES) >= 12


@pytest.mark.parametrize("path", FILES, ids=lambda p: p.stem)
def test_an_older_file_checks_as_current_and_refresh_changes_only_header_cells(path, tmp_path):
    assert xlpivot.check(path).ok
    assert main(["check", "--strict", str(path)]) == 0
    copy = tmp_path / path.name
    shutil.copy(path, copy)
    before = cells(copy)
    assert xlpivot.refresh(copy).ok
    after = cells(copy)
    changed = {k for k in before.keys() | after.keys() if before.get(k) != after.get(k)}
    header_rows = {4, 5, 6}  # the pivot starts at A4; the header takes at most two rows
    assert all(int("".join(ch for ch in k if ch.isdigit())) in header_rows for k in changed), (
        changed
    )
    assert xlpivot.check(copy).ok
