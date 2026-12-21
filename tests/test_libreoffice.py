"""LibreOffice opens each file headless and rebuilds the pivots. Its CSV numbers must agree."""

import csv
import shutil
import subprocess

import pytest
from conftest import BUILDERS

SOFFICE = shutil.which("soffice") or shutil.which("libreoffice")
pytestmark = pytest.mark.skipif(SOFFICE is None, reason="LibreOffice is not installed.")

FILTER = "csv:Text - txt - csv (StarCalc):44,34,76,1,,0,false,true,false,false,false,-1"


def convert(path, outdir):
    subprocess.run(
        [
            SOFFICE,
            "--headless",
            f"-env:UserInstallation=file://{outdir}/profile",
            "--convert-to",
            FILTER,
            "--outdir",
            str(outdir),
            str(path),
        ],
        check=True,
        capture_output=True,
        timeout=180,
    )
    return outdir / f"{path.stem}-Summary.csv"


def numbers(rows):
    out = []
    for row in rows:
        for cell in row:
            try:
                out.append(float(cell))
            except ValueError:
                pass
    return out


@pytest.mark.parametrize("name", sorted(BUILDERS))
def test_libreoffice_rebuilds_the_same_numbers(name, tmp_path):
    wb = BUILDERS[name]()
    path = tmp_path / f"{name}.xlsx"
    wb.save(path)
    rows = list(csv.reader(convert(path, tmp_path).open(newline="")))
    expected = []
    for ws_cell_row in wb["Summary"].iter_rows(values_only=True):
        expected.append([v for v in ws_cell_row if isinstance(v, (int, float))])
    want = sorted(x for r in expected for x in r)
    assert sorted(numbers(rows)) == pytest.approx(want)
