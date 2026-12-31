"""Every code block in the README runs as written, against a small fixture.

Blocks are the indented ones. Python blocks run in a fresh namespace that has ``wb`` (a workbook
with a Data and a Summary sheet), ``df`` (a DataFrame) and ``pandas``. Command line blocks run
each line through the xlpivot command. Doctest blocks are compared with their printed output. The
only blocks not run are the ones that install packages.
"""

import contextlib
import doctest
import glob
import io
import pathlib
import shlex

import openpyxl
import pytest
from helpers import workbook

import xlpivot
from xlpivot.cli import main

README = pathlib.Path(__file__).parent.parent / "README.md"
INSTALL = ("pip install", "python -m venv")


def blocks() -> list[str]:
    found: list[str] = []
    current: list[str] = []
    fenced = False
    for line in [*README.read_text().split("\n"), ""]:
        if line.startswith("```"):
            fenced = not fenced
            continue
        if fenced:  # fenced blocks need Databricks or a volume, see test_fenced_blocks_compile
            continue
        if line.startswith("    "):
            current.append(line[4:])
        elif not line.strip() and current:
            current.append("")
        elif current:
            while current and not current[-1]:
                current.pop()
            found.append("\n".join(current))
            current = []
    return found


BLOCKS = blocks()


def kind(block: str) -> str:
    if block.startswith(INSTALL):
        return "install"
    if block.startswith(">>>"):
        return "doctest"
    if block.startswith("xlpivot "):
        return "shell"
    if block.startswith("output: "):
        return "spec"
    return "python"


CSV = (
    "Region,Quarter,Date,Revenue,Units\n"
    "East,Q1,2026-01-05,100,3\nWest,Q1,2026-02-10,250.5,4\n"
    "East,Q2,2026-04-01,120,2\nNorth,Q2,2026-05-20,90,5\nWest,Q2,2026-07-02,80,1\n"
)


def fixtures(folder: pathlib.Path, sales_has_pivot: bool) -> None:
    """sales.xlsx has a pivot only for blocks that read one. The others add their own."""
    (folder / "sales.csv").write_text(CSV)
    (folder / "report.yml").write_text(next(b for b in BLOCKS if kind(b) == "spec"))
    orders = workbook()
    orders["Data"].title = "Orders"
    orders.save(folder / "orders.xlsx")
    for name in ("sales.xlsx", "report.xlsx", "other.xlsx", "reports/a.xlsx", "reports/b.xlsx"):
        wb = workbook()
        if name != "sales.xlsx" or sales_has_pivot:
            xlpivot.add(
                wb["Data"], target=wb["Summary"]["A3"], rows=["Region"],
                values={"Revenue": "sum"}, name="RevenueByRegion",
            )  # fmt: skip
        path = folder / name
        path.parent.mkdir(exist_ok=True)
        wb.save(path)


def test_the_readme_has_code_blocks_and_each_one_is_classified():
    assert len(BLOCKS) >= 14
    assert {kind(b) for b in BLOCKS} == {"install", "python", "shell", "doctest", "spec"}


@pytest.mark.parametrize("index", range(len(BLOCKS)))
def test_readme_block_runs_as_written(index, tmp_path, monkeypatch):
    block = BLOCKS[index]
    what = kind(block)
    if what == "install":
        return
    pd = pytest.importorskip("pandas")
    fixtures(tmp_path, what == "doctest" or "xlpivot.check(" in block)
    monkeypatch.chdir(tmp_path)
    frame = pd.DataFrame(
        {"Region": ["East", "West", "East"], "Quarter": ["Q1", "Q1", "Q2"], "Revenue": [1, 2, 3]}
    )
    if what == "python":
        namespace = {
            "wb": openpyxl.load_workbook("sales.xlsx"),
            "df": frame,
            "pandas": pd,
            "xlpivot": xlpivot,
        }
        exec(compile(block, f"README block {index}", "exec"), namespace)
    elif what == "spec":
        info = xlpivot.build_report("report.yml")
        assert len(info.pivots) == 2 and xlpivot.check(info.out).ok
    elif what == "shell":
        for line in block.split("\n"):
            words = shlex.split(line.split("#")[0])
            if not words:
                continue
            args = [a for w in words[1:] for a in (sorted(glob.glob(w)) if "*" in w else [w])]
            with contextlib.redirect_stdout(io.StringIO()):
                assert main(args) in (0, 1), line
    else:
        test = doctest.DocTestParser().get_doctest(
            block, {"pandas": pd}, f"README block {index}", None, 0
        )
        runner = doctest.DocTestRunner(optionflags=doctest.NORMALIZE_WHITESPACE)
        runner.run(test)
        assert runner.failures == 0


def fenced_python() -> list[str]:
    found: list[str] = []
    current: list[str] | None = None
    for line in README.read_text().split("\n"):
        if line.startswith("```python"):
            current = []
        elif line.startswith("```") and current is not None:
            found.append("\n".join(current))
            current = None
        elif current is not None:
            current.append(line)
    return found


def test_fenced_blocks_compile():
    # They need a Spark session and a Unity Catalog volume, so they are compiled, not run.
    code = fenced_python()
    assert len(code) >= 2
    for block in code:
        compile(block, "README fenced block", "exec")
