# xlpivot

Add native, interactive Excel pivot tables to workbooks built with openpyxl.

Status: pre-alpha. The project scaffold is in place. Writing pivots is not implemented yet.

## Plan

- Write the three pivot parts (table, cache definition, records) from the Office Open XML specification, checked against files made by Excel itself.
- Fill the cells with the real numbers, computed in Python, so the file looks right before Excel refreshes it.
- Raise `UnsupportedPivotFeature` for anything xlpivot does not write, and name the feature.

## Development

    python -m venv .venv
    .venv/bin/pip install -e ".[dev]"
    .venv/bin/pytest

Supported Python versions: 3.10 to 3.13.

## License

Apache 2.0.
