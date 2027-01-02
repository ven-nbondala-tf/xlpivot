"""Build a whole workbook of pivot tables from a spec file (YAML, or a dict).

The spec names the data sources, the sheets and the pivots on them. The whole spec is checked
before anything is written, and every error names its place in the file, for example
``sheets[0].pivots[1].values (line 14): the source 'usage' has no field 'Costs'``.

YAML needs the ``xlpivot[yaml]`` extra (PyYAML). A dict needs nothing beyond openpyxl.
"""

from __future__ import annotations

import difflib
import os
import re
from collections.abc import Mapping
from dataclasses import dataclass, field
from typing import Any, NoReturn

import openpyxl
from openpyxl.styles import Font
from openpyxl.utils import range_boundaries

from xlpivot import dashboard
from xlpivot.api import PivotInfo, add, save_to
from xlpivot.errors import PivotError, PivotValidationError
from xlpivot.frame import _sheet_name_problem, fill_data_sheet, read_any_frame
from xlpivot.sources import read_file

Path = tuple[str | int, ...]

TOP_KEYS = ("output", "sources", "sheets", "theme", "dashboard")
SOURCE_KEYS = ("path", "table", "frame", "sheet", "parse_dates")
SHEET_KEYS = ("name", "title", "pivots")
FIELD_LISTS = ("rows", "columns", "filters")
FLAGS = (
    "grand_total_row",
    "grand_total_column",
    "values_on_rows",
    "classic",
    "repeat_item_labels",
    "refresh_on_open",
    "autofit",
)
TEXTS = (
    "layout",
    "subtotal_position",
    "subtotal_function",
    "style",
    "currency_symbol",
    "row_header_caption",
    "column_header_caption",
)
MAPPINGS = (
    "sort",
    "sort_by_value",
    "show_values_as",
    "group_dates",
    "filter_values",
    "hide_items",
)
PIVOT_KEYS = (
    "source",
    "at",
    "name",
    *FIELD_LISTS,
    "values",
    "subtotals",
    *FLAGS,
    *TEXTS,
    *MAPPINGS,
)
_CELL = re.compile(r"[A-Za-z]{1,3}[1-9][0-9]*")
_SPEC_SUFFIXES = (".yml", ".yaml", ".json")


class ReportSpecError(PivotValidationError):
    """The spec is wrong. The message lists every problem with its path and line."""


@dataclass(frozen=True)
class ReportInfo:
    """What ``build_report`` returns."""

    out: str
    sheets: list[str]
    pivots: list[PivotInfo]
    rows: dict[str, int] = field(default_factory=dict)


def is_spec_file(path: str | os.PathLike[str]) -> bool:
    """True for a path that names a spec file by its extension."""
    return os.fspath(path).lower().endswith(_SPEC_SUFFIXES)


# ---------------------------------------------------------------- loading with line numbers


def _load_yaml(text: str) -> tuple[Any, dict[Path, int]]:
    try:
        import yaml
    except ImportError as why:  # pragma: no cover - the extra is installed in the tests
        raise PivotValidationError(
            "Reading a YAML spec needs PyYAML: pip install 'xlpivot[yaml]'"
        ) from why
    lines: dict[Path, int] = {}
    duplicates: list[tuple[Path, int]] = []
    loader = yaml.SafeLoader(text)
    try:
        node = loader.get_single_node()
        if node is None:
            raise ReportSpecError("The spec file is empty.")

        seen: set[int] = set()

        def walk(n: Any, path: Path) -> Any:
            lines.setdefault(path, n.start_mark.line + 1)
            if isinstance(n, yaml.MappingNode | yaml.SequenceNode):
                if id(n) in seen:  # an alias: a few of them can expand to gigabytes
                    raise ReportSpecError(
                        f"{_fmt(path)} (line {n.start_mark.line + 1}): anchors, aliases and "
                        "merge keys (&, *, <<) are not allowed in a spec. Write the values out."
                    )
                seen.add(id(n))
            if isinstance(n, yaml.MappingNode):
                out: dict[Any, Any] = {}
                for k, v in n.value:
                    if k.tag == "tag:yaml.org,2002:merge":
                        raise ReportSpecError(
                            f"{_fmt(path)} (line {k.start_mark.line + 1}): anchors, aliases and "
                            "merge keys (&, *, <<) are not allowed in a spec. Write the values out."
                        )
                    key = loader.construct_object(k, deep=True)
                    sub = (*path, key)
                    if key in out:
                        duplicates.append((sub, k.start_mark.line + 1))
                    lines[sub] = k.start_mark.line + 1
                    out[key] = walk(v, sub)
                return out
            if isinstance(n, yaml.SequenceNode):
                return [walk(v, (*path, i)) for i, v in enumerate(n.value)]
            return loader.construct_object(n, deep=True)

        data = walk(node, ())
    except yaml.YAMLError as why:
        mark = getattr(why, "problem_mark", None)
        where = f" (line {mark.line + 1})" if mark is not None else ""
        problem = getattr(why, "problem", None) or str(why)
        raise ReportSpecError(f"The spec is not valid YAML{where}: {problem}") from None
    finally:
        loader.dispose()
    if duplicates:
        raise ReportSpecError(
            "\n".join(
                f"{_fmt(path)} (line {line}): the key {path[-1]!r} appears twice."
                for path, line in duplicates
            )
        )
    return data, lines


def _fmt(path: Path) -> str:
    out = ""
    for part in path:
        out += f"[{part}]" if isinstance(part, int) else (f".{part}" if out else str(part))
    return out or "the spec"


class _Problems:
    def __init__(self, lines: dict[Path, int]) -> None:
        self.lines = lines
        self.items: list[str] = []

    def line(self, path: Path) -> int | None:
        for n in range(len(path), -1, -1):
            if path[:n] in self.lines:
                return self.lines[path[:n]]
        return None

    def add(self, path: Path, message: str) -> None:
        line = self.line(path)
        where = f" (line {line})" if line else ""
        self.items.append(f"{_fmt(path)}{where}: {message}")

    def fail(self, path: Path, message: str) -> NoReturn:
        self.add(path, message)
        self.raise_if_any()
        raise AssertionError("unreachable")  # pragma: no cover

    def raise_if_any(self) -> None:
        if self.items:
            plural = "problems" if len(self.items) > 1 else "problem"
            head = f"The spec has {len(self.items)} {plural}; nothing was written.\n"
            raise ReportSpecError(head + "\n".join(f"  {item}" for item in self.items))


# ---------------------------------------------------------------- structure


def _keys(
    node: Any, path: Path, allowed: tuple[str, ...], problems: _Problems, what: str
) -> dict[str, Any] | None:
    if not isinstance(node, Mapping):
        problems.add(path, f"{what} must be a mapping with the keys {', '.join(allowed)}.")
        return None
    clean: dict[str, Any] = {}
    for key, value in node.items():
        if key not in allowed:
            hint = difflib.get_close_matches(str(key), allowed, n=1)
            more = f" Did you mean {hint[0]!r}?" if hint else ""
            problems.add(
                (*path, key),
                f"unknown key {key!r}. Allowed keys: {', '.join(allowed)}.{more}",
            )
        else:
            clean[key] = value
    return clean


def _text_list(node: Any, path: Path, problems: _Problems) -> list[str] | None:
    if not isinstance(node, list) or not all(isinstance(x, str) and x for x in node):
        problems.add(path, "must be a list of field names, for example [Region, Quarter].")
        return None
    return list(node)


def _values(node: Any, path: Path, problems: _Problems) -> list[tuple[Any, ...]] | None:
    """Value fields as a list of (field, function[, format]) tuples."""
    out: list[tuple[Any, ...]] = []
    shape = (
        "must map each field to a function, such as {Cost: sum} or {Cost: [sum, currency]}, "
        "or be a list of [field, function, format] lists."
    )
    if isinstance(node, Mapping):
        for key, spec in node.items():
            if not isinstance(key, str) or not key:
                problems.add(path, shape)
                return None
            if isinstance(spec, str):
                out.append((key, spec))
            elif isinstance(spec, list) and 1 <= len(spec) <= 2 and isinstance(spec[0], str):
                out.append((key, *spec))
            else:
                problems.add((*path, key), "give a function (sum) or [function, format].")
                return None
    elif isinstance(node, list) and node:
        for i, item in enumerate(node):
            ok = isinstance(item, list) and 2 <= len(item) <= 3
            if not ok or not isinstance(item[0], str) or not isinstance(item[1], str):
                problems.add((*path, i), "give [field, function] or [field, function, format].")
                return None
            out.append(tuple(item))
    else:
        problems.add(path, shape)
        return None
    if not out:
        problems.add(path, shape)
        return None
    return out


def _pivot(node: Any, path: Path, sources: set[str], problems: _Problems) -> dict[str, Any] | None:
    clean = _keys(node, path, PIVOT_KEYS, problems, "a pivot")
    if clean is None:
        return None
    ok = True
    src = clean.get("source")
    if src not in sources:
        found = ", ".join(sorted(sources)) or "none"
        problems.add((*path, "source"), f"the source {src!r} is not defined. Sources: {found}.")
        ok = False
    at = clean.get("at")
    if at is not None and (not isinstance(at, str) or not _CELL.fullmatch(at)):
        problems.add((*path, "at"), f"must be a cell such as A3, found {at!r}.")
        ok = False
    for key in FIELD_LISTS:
        if key in clean and _text_list(clean[key], (*path, key), problems) is None:
            ok = False
    if "values" not in clean:
        problems.add(path, "needs values, for example values: {Revenue: sum}.")
        ok = False
    else:
        values = _values(clean["values"], (*path, "values"), problems)
        if values is None:
            ok = False
        else:
            clean["values"] = values
    if "name" in clean and not (isinstance(clean["name"], str) and clean["name"]):
        problems.add((*path, "name"), "must be text.")
        ok = False
    for key in FLAGS:
        if key in clean and not isinstance(clean[key], bool):
            problems.add((*path, key), f"must be true or false, found {clean[key]!r}.")
            ok = False
    for key in TEXTS:
        if key in clean and not isinstance(clean[key], str):
            problems.add((*path, key), f"must be text, found {clean[key]!r}.")
            ok = False
    for key in MAPPINGS:
        if key in clean and not isinstance(clean[key], Mapping):
            problems.add((*path, key), "must be a mapping, for example {Region: descending}.")
            ok = False
    sub = clean.get("subtotals")
    if "subtotals" in clean and not isinstance(sub, bool | Mapping):
        problems.add((*path, "subtotals"), "must be false or a mapping such as {Quarter: false}.")
        ok = False
    return clean if ok else None


def _spec(data: Any, problems: _Problems) -> dict[str, Any] | None:
    top = _keys(data, (), TOP_KEYS, problems, "the spec")
    if top is None:
        return None
    for key in ("output", "sources", "sheets"):
        if key not in top and not (key == "sheets" and "dashboard" in top):
            problems.add((), f"needs {key}.")
    if "theme" in top and "dashboard" not in top:
        problems.add(("theme",), "applies to a dashboard, and the spec has no dashboard section.")
    sources: dict[str, dict[str, Any]] = {}
    raw = top.get("sources")
    if "sources" in top and (not isinstance(raw, Mapping) or not raw):
        problems.add(
            ("sources",), "must name at least one source, such as usage: {path: usage.csv}."
        )
    elif isinstance(raw, Mapping):
        for name, body in raw.items():
            path: Path = ("sources", name)
            bad = _sheet_name_problem(name)
            if not isinstance(name, str) or bad:
                problems.add(
                    path,
                    f"the source name {name!r} {bad or 'must be text'}. It names the data sheet.",
                )
                continue
            clean = _keys(body, path, SOURCE_KEYS, problems, "a source")
            if clean is None:
                continue
            if sum(k in clean for k in ("path", "table", "frame")) != 1:
                problems.add(
                    path,
                    "needs exactly one of path (a file), table (a Spark table) or frame "
                    "(a DataFrame, in a Python dict spec).",
                )
                continue
            if "frame" in clean and isinstance(clean["frame"], str | int | float | bool | list):
                problems.add(
                    (*path, "frame"),
                    "must be a DataFrame, so frame works in a Python dict spec, not in a "
                    "spec file. Use path: for a file.",
                )
                continue
            for key in ("path", "table", "sheet"):
                if key in clean and not (isinstance(clean[key], str) and clean[key]):
                    problems.add((*path, key), "must be text.")
            if (
                "parse_dates" in clean
                and _text_list(clean["parse_dates"], (*path, "parse_dates"), problems) is None
            ):
                continue
            if "path" not in clean and ("sheet" in clean or "parse_dates" in clean):
                problems.add(path, "sheet and parse_dates apply to files, not to a table or frame.")
                continue
            sources[name] = clean
    if len({n.casefold() for n in sources}) != len(sources):
        problems.add(("sources",), "two sources have the same name, ignoring case.")
    sheets = top.get("sheets")
    names: set[str] = set()
    taken = {n.casefold() for n in sources}
    if "sheets" in top and (not isinstance(sheets, list) or not sheets):
        problems.add(("sheets",), "must be a list with at least one sheet.")
    elif isinstance(sheets, list):
        for i, sheet in enumerate(sheets):
            path = ("sheets", i)
            clean = _keys(sheet, path, SHEET_KEYS, problems, "a sheet")
            if clean is None:
                continue
            sheet_name: Any = clean.get("name")
            bad = _sheet_name_problem(sheet_name) if "name" in clean else "is missing"
            if bad:
                problems.add((*path, "name"), f"the sheet name {sheet_name!r} {bad}.")
            elif sheet_name.casefold() in names:
                problems.add((*path, "name"), f"the sheet name {sheet_name!r} is used twice.")
            elif sheet_name.casefold() in taken:
                problems.add(
                    (*path, "name"),
                    f"the sheet name {sheet_name!r} is also a source name. Every source gets "
                    "a data sheet of its own name.",
                )
            else:
                names.add(sheet_name.casefold())
            if "title" in clean and not isinstance(clean["title"], str):
                problems.add((*path, "title"), "must be text.")
            plist = clean.get("pivots")
            if not isinstance(plist, list) or not plist:
                problems.add((*path, "pivots"), "must be a list with at least one pivot.")
                continue
            for j, item in enumerate(plist):
                made = _pivot(item, (*path, "pivots", j), set(sources), problems)
                if made is not None:
                    plist[j] = made
    if "output" in top and not (
        isinstance(top["output"], str) and top["output"].lower().endswith(".xlsx")
    ):
        problems.add(("output",), "must be a file name ending in .xlsx.")
    if "dashboard" in top:
        reserved = {dashboard.DASHBOARD_SHEET.casefold(), dashboard.PIVOT_SHEET.casefold()}
        for clash in sorted((names | taken) & reserved):
            problems.add(
                ("dashboard",),
                f"the name {clash!r} is used by a sheet or a source, and the dashboard needs it "
                f"for its own sheets ({dashboard.DASHBOARD_SHEET}, {dashboard.PIVOT_SHEET}).",
            )
        top["dashboard"] = dashboard.validate(
            top["dashboard"], ("dashboard",), set(sources), problems
        )
        top["theme_colors"] = dashboard.resolve_theme(top.get("theme"), ("theme",), problems)
    return {**top, "sources": sources}


# ---------------------------------------------------------------- building


def _field_problems(
    pivot: dict[str, Any], path: Path, heads: list[str], source: str, problems: _Problems
) -> None:
    lowered = {h.casefold(): h for h in heads}

    def check(name: Any, where: Path) -> None:
        if not isinstance(name, str) or name in heads:
            return
        hint = difflib.get_close_matches(name, heads, n=1, cutoff=0.6)
        more = f" Did you mean {hint[0]!r}?" if hint else ""
        if name.casefold() in lowered:
            more = f" Did you mean {lowered[name.casefold()]!r}? Field names are case sensitive."
        problems.add(
            where,
            f"the source {source!r} has no field {name!r}. Fields found: {', '.join(heads)}.{more}",
        )

    for key in FIELD_LISTS:
        for name in pivot.get(key, []):
            check(name, (*path, key))
    for item in pivot["values"]:
        check(item[0], (*path, "values"))
    for key in ("sort", "sort_by_value", "group_dates", "filter_values", "hide_items"):
        for name in pivot.get(key, {}):
            check(name, (*path, key))
    for name in pivot.get("show_values_as", {}):
        if isinstance(name, str) and name not in heads and ":" in name:
            continue  # "Field:function" names a field used twice
        check(name, (*path, "show_values_as"))
    if isinstance(pivot.get("subtotals"), Mapping):
        for name in pivot["subtotals"]:
            check(name, (*path, "subtotals"))


def _read_table(table: str) -> tuple[list[str], list[list[Any]], list[int]]:
    try:
        from pyspark.sql import SparkSession
    except ImportError as why:
        raise PivotValidationError(
            f"The table {table!r} needs Spark. Run the spec on Databricks, or point the source "
            "at a file with path:."
        ) from why
    session = SparkSession.getActiveSession()
    if session is None:
        raise PivotValidationError(f"There is no active Spark session to read {table!r}.")
    return read_any_frame(session.table(table))


def _inside(base: str, file: str) -> str:
    """The full path of ``file`` (relative to ``base``), or an error if it leaves ``base``."""
    full = file if os.path.isabs(file) else os.path.join(base, file)
    root, real = os.path.realpath(base), os.path.realpath(full)
    if os.path.commonpath([root, real]) != root:
        raise PivotValidationError(
            f"{file!r} is outside the folder of the spec ({base}). Move the file into that "
            "folder, or pass allow_outside_base=True (--allow-outside-base on the command line)."
        )
    return full


_FILE_FORMATS = {"avro", "binaryfile", "csv", "delta", "json", "orc", "parquet", "text", "xml"}
_TABLE_PART = re.compile(r"[A-Za-z0-9_][A-Za-z0-9_\-]*")


def _plain_table_name(table: str) -> None:
    """Accept catalog.schema.table only, so a table source cannot name a file (csv.`/path`)."""
    parts = table.split(".")
    if not 1 <= len(parts) <= 3 or not all(_TABLE_PART.fullmatch(p) for p in parts):
        raise PivotValidationError(
            f"{table!r} is not a plain table name such as catalog.schema.table. Names with "
            "quotes, paths or other characters need allow_outside_base=True "
            "(--allow-outside-base on the command line)."
        )
    if len(parts) == 2 and parts[0].casefold() in _FILE_FORMATS:
        raise PivotValidationError(
            f"{table!r} names a file format, not a table. Use a catalog.schema.table name."
        )


def _load_source(
    name: str, body: dict[str, Any], base: str, allow_outside: bool
) -> tuple[list[str], list[list[Any]], list[int]]:
    if "frame" in body:
        return read_any_frame(body["frame"])
    if "table" in body:
        if not allow_outside:
            _plain_table_name(body["table"])
        return _read_table(body["table"])
    file = body["path"]
    full = os.path.join(base, file) if allow_outside else _inside(base, file)
    ext = os.path.splitext(full)[1].lower()
    if ext != ".xlsx" and "sheet" in body:
        raise PivotValidationError("sheet applies to .xlsx files only.")
    if ext != ".csv" and body.get("parse_dates"):
        raise PivotValidationError("parse_dates applies to .csv files only.")
    return read_file(full, sheet=body.get("sheet"), parse_dates=body.get("parse_dates", ()))


def _box(info: PivotInfo, n_filters: int) -> tuple[int, int, int, int]:
    c0, r0, c1, r1 = range_boundaries(info.location)
    return c0, max(1, r0 - (n_filters + 1 if n_filters else 0)), c1, r1


def build_report(
    spec: str | os.PathLike[str] | Mapping[str, Any],
    *,
    out: str | os.PathLike[str] | None = None,
    base_dir: str | os.PathLike[str] | None = None,
    allow_outside_base: bool = False,
) -> ReportInfo:
    """Build a workbook with several pivot tables from a spec file or a dict.

    The spec lists the data ``sources`` (a CSV, parquet or Excel file, or a Spark ``table`` on
    Databricks), the ``sheets`` and the ``pivots`` on each sheet. Every source becomes a data
    sheet named after it. The whole spec is validated before the workbook is written, and each
    error names its place in the spec, with the line number for a YAML file.

    Parameters
    ----------
    spec : str, path or dict
        A ``.yml``, ``.yaml`` or ``.json`` file (YAML needs ``xlpivot[yaml]``), or a dict with
        the same keys. Relative paths in the spec are read from the spec file's folder, or from
        ``base_dir``, or from the current folder for a dict.
    out : str or path, optional
        Where to write the workbook, instead of ``output`` in the spec.
    base_dir : str or path, optional
        The folder that relative source paths and ``output`` are relative to.
    allow_outside_base : bool, default False
        By default a source path and ``output`` must stay inside that folder, after following
        symbolic links, so a spec written by someone else cannot read or overwrite other files.
        Set it to allow absolute paths and ``..``. ``out`` is always trusted.

    Returns
    -------
    ReportInfo
        ``out``, the report ``sheets``, the ``pivots`` and the row count of each source.

    Raises
    ------
    ReportSpecError
        The spec has problems. The message lists each one with its path and line.
    PivotValidationError
        A source could not be read, or a pivot request was refused.

    Examples
    --------
    >>> xlpivot.build_report("report.yml")  # doctest: +SKIP
    ReportInfo(out='cost-report.xlsx', sheets=['Summary', 'By month'], ...)
    """
    lines: dict[Path, int] = {}
    if isinstance(spec, Mapping):
        data: Any = _plain(spec)
        base = os.fspath(base_dir) if base_dir is not None else os.getcwd()
    else:
        file = os.fspath(spec)
        try:
            with open(file, encoding="utf-8-sig") as handle:
                text = handle.read()
        except OSError as why:
            raise PivotValidationError(f"The spec file {file!r} could not be read: {why}.") from why
        data, lines = _load_yaml(text)
        base = (
            os.fspath(base_dir) if base_dir is not None else os.path.dirname(os.path.abspath(file))
        )
    problems = _Problems(lines)
    top = _spec(data, problems)
    problems.raise_if_any()
    assert top is not None

    heads: dict[str, list[str]] = {}
    tables: dict[str, tuple[list[list[Any]], list[int]]] = {}
    for name, body in top["sources"].items():
        try:
            h, table, date_only = _load_source(name, body, base, allow_outside_base)
        except PivotError as why:
            problems.add(("sources", name), str(why))
            continue
        heads[name], tables[name] = h, (table, date_only)
    if top.get("dashboard"):
        dashboard.field_problems(top["dashboard"], ("dashboard",), heads, problems)
    for i, sheet in enumerate(top.get("sheets", [])):
        for j, pivot in enumerate(sheet["pivots"]):
            if pivot["source"] in heads:
                _field_problems(
                    pivot,
                    ("sheets", i, "pivots", j),
                    heads[pivot["source"]],
                    pivot["source"],
                    problems,
                )
    problems.raise_if_any()

    wb = openpyxl.Workbook()
    first = wb.active
    assert first is not None
    wb.remove(first)
    dash = wb.create_sheet(dashboard.DASHBOARD_SHEET) if top.get("dashboard") else None
    sheets = {s["name"]: wb.create_sheet(s["name"]) for s in top.get("sheets", [])}
    pivots_ws = wb.create_sheet(dashboard.PIVOT_SHEET) if top.get("dashboard") else None
    data_sheets = {n: wb.create_sheet(n) for n in top["sources"]}
    for n, ws in data_sheets.items():
        fill_data_sheet(ws, heads[n], *tables[n])
        if dash is not None:
            dashboard.style_data_table(ws, n, len(heads[n]), len(tables[n][0]))
    infos: list[PivotInfo] = []
    boxes: dict[str, list[tuple[tuple[int, int, int, int], str]]] = {}
    next_row: dict[str, int] = {}  # the first free row of a sheet, for pivots without "at"
    counter = 0
    for i, sheet in enumerate(top.get("sheets", [])):
        ws = sheets[sheet["name"]]
        if sheet.get("title"):
            ws["A1"] = sheet["title"]
            ws["A1"].data_type = "s"
            ws["A1"].font = Font(bold=True, size=14)
            ws.row_dimensions[1].height = 22
            next_row[ws.title] = 3
            boxes.setdefault(ws.title, []).append(((1, 1, 1, 1), "the sheet title in A1"))
        for j, pivot in enumerate(sheet["pivots"]):
            path: Path = ("sheets", i, "pivots", j)
            counter += 1
            options = {
                k: v
                for k, v in pivot.items()
                if k not in ("source", "at", "name", "values", *FIELD_LISTS)
            }
            for key in ("sort", "sort_by_value", "group_dates", "filter_values", "hide_items"):
                if key in options:
                    options[key] = dict(options[key])
            if "show_values_as" in options:
                options["show_values_as"] = _show_as(options["show_values_as"], pivot["values"])
            if isinstance(options.get("subtotals"), Mapping):
                options["subtotals"] = dict(options["subtotals"])
            n_filters = len(pivot.get("filters", []))
            if "at" in pivot:
                at = pivot["at"].upper()
            else:  # the next free place on the sheet, with room for the filters above
                start = next_row.get(ws.title, 1)
                at = f"A{max(3, start + (n_filters + 1 if n_filters else 0))}"
            try:
                info = add(
                    data_sheets[pivot["source"]],
                    target=ws[at],
                    name=pivot.get("name", f"Pivot{counter}"),
                    rows=pivot.get("rows", []),
                    columns=pivot.get("columns", []),
                    filters=pivot.get("filters", []),
                    values=pivot["values"],
                    **options,
                )
            except PivotError as why:
                problems.fail(path, str(why))
            box = _box(info, n_filters)
            next_row[ws.title] = box[3] + 3  # two empty rows between pivots
            for other, label in boxes.get(ws.title, []):
                if not (
                    box[2] < other[0] or other[2] < box[0] or box[3] < other[1] or other[3] < box[1]
                ):
                    problems.add(
                        path, f"the pivot {info.name!r} at {info.location} overlaps {label}."
                    )
            boxes.setdefault(ws.title, []).append(
                (box, f"the pivot {info.name!r} at {info.location}")
            )
            infos.append(info)
    problems.raise_if_any()
    if dash is not None and pivots_ws is not None:
        infos += dashboard.build(
            wb, top, data_sheets, heads, tables, dash, pivots_ws, top["theme_colors"], problems
        )

    if out is not None:
        target = os.fspath(out)
    else:
        try:
            target = (
                os.path.join(base, top["output"])
                if allow_outside_base
                else _inside(base, top["output"])
            )
        except PivotValidationError as why:
            problems.fail(("output",), str(why))
    for body in top["sources"].values():
        if "path" in body:
            file = os.path.join(base, body["path"])
            if os.path.realpath(file) == os.path.realpath(target):
                raise PivotValidationError(
                    f"The output {target!r} is also a source file. Choose another output name."
                )
    folder = os.path.dirname(target) or "."
    if not os.path.isdir(folder):
        raise PivotValidationError(f"The output folder {folder!r} does not exist.")
    save_to(wb, target)
    return ReportInfo(
        out=target,
        sheets=([dashboard.DASHBOARD_SHEET] if dash is not None else []) + list(sheets),
        pivots=infos,
        rows={n: len(tables[n][0]) for n in tables},
    )


def _show_as(mapping: Mapping[Any, Any], values: list[tuple[Any, ...]]) -> dict[Any, Any]:
    """Keys like "Revenue:sum" become the pair ("Revenue", "sum") that add takes."""
    out: dict[Any, Any] = {}
    pairs = {(v[0], v[1]) for v in values}
    for key, kind in mapping.items():
        field_, sep, func = str(key).rpartition(":")
        out[(field_, func) if sep and (field_, func) in pairs else key] = kind
    return out


def _plain(node: Any) -> Any:
    if isinstance(node, Mapping):
        return {k: _plain(v) for k, v in node.items()}
    if isinstance(node, list | tuple):
        return [_plain(v) for v in node]
    return node


__all__ = ["ReportInfo", "ReportSpecError", "build_report", "is_spec_file"]
