# Contributing

## Set up

    python -m venv .venv
    .venv/bin/pip install -e ".[dev]"

## Checks to run before a pull request

    .venv/bin/ruff check .
    .venv/bin/ruff format --check xlpivot tests
    .venv/bin/mypy xlpivot
    .venv/bin/pytest

The LibreOffice tests run when `soffice` is installed and are skipped otherwise. CI runs them.

## Adding a pivot layout

xlpivot writes a layout only when it matches a pivot that Excel itself saved. A new layout needs:

1. A golden file: the pivot table, cache definition and cache records parts of a pivot that Excel saved, in `tests/golden/NN/`, with the cell values in `cells.json`. Build the pivot in Excel from the same source data the tests use.
2. A test that compares the XML xlpivot writes with the golden file, and one that compares the cell values.
3. An Excel check-pack file: a file made by xlpivot with the new layout, opened in Excel, refreshed, with no cell changing and no repair message.
4. An update to `docs/LIMITS.md`.

Open an issue first, so that the layout can be agreed before you build it.

## Style

Plain English in docs and error messages. No private data in test files.
