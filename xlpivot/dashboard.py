"""A designed report sheet: title, KPI tiles, charts and slicers drawn from pivot tables.

The ``dashboard`` section of a report spec describes the sheet. ``build_report`` turns it into
three kinds of sheet: the Dashboard itself, a "Pivot data" sheet with the pivots behind the KPI
tiles and the charts, and one styled data sheet for each source.
"""

from __future__ import annotations

import datetime as dt
import difflib
import html
import re
import zipfile
from collections.abc import Mapping
from typing import Any

from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter, range_boundaries
from openpyxl.worksheet.table import Table, TableStyleInfo

from xlpivot.api import PivotInfo, add
from xlpivot.charts import KINDS, add_chart
from xlpivot.errors import PivotError
from xlpivot.grouping import check_levels, level_name, outer_first
from xlpivot.slicers import add_slicer

DASHBOARD_SHEET = "Dashboard"
PIVOT_SHEET = "Pivot data"

DASH_KEYS = (
    "title",
    "subtitle",
    "kpis",
    "charts",
    "slicers",
    "columns",
    "chart_rows",
    "hide_pivot_sheet",
)
KPI_KEYS = ("label", "source", "value", "filter_values", "hide_items")
CHART_OPTION_KEYS = (
    "x_title",
    "y_title",
    "legend",
    "data_labels",
    "label_content",
    "label_format",
    "label_position",
    "gridlines",
    "grouping",
    "y_min",
    "y_max",
    "y_format",
    "x_label_rotation",
    "gap_width",
    "markers",
    "smooth",
    "font_size",
    "colors",
)
CHART_PIVOT_KEYS = (
    "source",
    "rows",
    "columns",
    "filters",
    "values",
    "group_dates",
    "sort",
    "sort_by_value",
    "filter_values",
    "hide_items",
    "show_values_as",
    "subtotals",
)
CHART_KEYS = ("title", "type", *CHART_PIVOT_KEYS, *CHART_OPTION_KEYS)
SLICER_KEYS = ("field", "source", "caption")
THEME_COLORS = ("primary", "accent", "surface", "text", "muted")

THEMES: dict[str, dict[str, Any]] = {
    "ocean": {
        "primary": "1F4E79",
        "accent": "2E86C1",
        "surface": "EAF2F8",
        "text": "1B2631",
        "muted": "566573",
        "series": ["1F4E79", "2E86C1", "85C1E9", "F39C12", "7F8C8D", "AED6F1"],
    },
    "slate": {
        "primary": "2C3E50",
        "accent": "5D6D7E",
        "surface": "ECF0F1",
        "text": "1C2833",
        "muted": "566573",
        "series": ["2C3E50", "5D6D7E", "AAB7B8", "E67E22", "2E86C1", "D5D8DC"],
    },
    "forest": {
        "primary": "1E5631",
        "accent": "4C9A2A",
        "surface": "EAF5E4",
        "text": "1B2B1F",
        "muted": "4F6455",
        "series": ["1E5631", "4C9A2A", "A4DE02", "F4A300", "6B705C", "CFE8BE"],
    },
    "mono": {
        "primary": "262626",
        "accent": "7F7F7F",
        "surface": "F2F2F2",
        "text": "1A1A1A",
        "muted": "595959",
        "series": ["262626", "7F7F7F", "BFBFBF", "404040", "A6A6A6", "D9D9D9"],
    },
}
_HEX = re.compile(r"^#?[0-9A-Fa-f]{6}$")
# the grid of the dashboard sheet: a narrow margin, then 24 columns
GRID = 24
GRID_WIDTH = 7.0  # characters
_PX_PER_CHAR = 7
_PX_PER_CM = 37.8
_FORMATS = {"currency", "number", "number2", "percent"}


# ---------------------------------------------------------------- colours


def _luminance(color: str) -> float:
    def channel(v: int) -> float:
        c = v / 255
        return c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4

    r, g, b = (int(color[i : i + 2], 16) for i in (0, 2, 4))
    return 0.2126 * channel(r) + 0.7152 * channel(g) + 0.0722 * channel(b)


def contrast(a: str, b: str) -> float:
    """WCAG contrast ratio of two six digit hex colours, from 1 to 21."""
    la, lb = _luminance(a.lstrip("#")), _luminance(b.lstrip("#"))
    hi, lo = max(la, lb), min(la, lb)
    return (hi + 0.05) / (lo + 0.05)


def resolve_theme(node: Any, path: tuple[Any, ...], problems: Any) -> dict[str, Any]:
    """The theme colours from the spec's ``theme`` value, with every colour checked."""
    name = "ocean"
    custom: Mapping[str, Any] = {}
    if node is None:
        pass
    elif isinstance(node, str):
        name = node
    elif isinstance(node, Mapping):
        for key in node:
            if key not in ("name", "colors"):
                problems.add((*path, key), "unknown key. A theme has name and colors.")
        name = node.get("name", "ocean")
        custom = node.get("colors") or {}
        if not isinstance(custom, Mapping):
            problems.add((*path, "colors"), "must be a mapping such as {primary: '1F4E79'}.")
            custom = {}
    else:
        problems.add(path, "must be a theme name or a mapping with colors.")
    if name not in THEMES:
        hint = difflib.get_close_matches(str(name), list(THEMES), n=1)
        more = f" Did you mean {hint[0]!r}?" if hint else ""
        problems.add(path, f"unknown theme {name!r}. Themes: {', '.join(THEMES)}.{more}")
        name = "ocean"
    theme = {**THEMES[name], "series": list(THEMES[name]["series"])}
    for key, value in custom.items():
        if key not in THEME_COLORS:
            problems.add(
                (*path, "colors", key), f"unknown colour. Colours: {', '.join(THEME_COLORS)}."
            )
        elif not isinstance(value, str) or not _HEX.match(value):
            problems.add(
                (*path, "colors", key), f"must be six hex digits such as '1F4E79', found {value!r}."
            )
        else:
            theme[key] = value.lstrip("#").upper()
    if "primary" in custom or "accent" in custom:
        theme["series"] = [theme["primary"], theme["accent"], *theme["series"][2:]]
    checks = (
        ("primary", "FFFFFF", "the title banner text (white) on primary"),
        ("text", theme["surface"], "text on surface"),
        ("muted", theme["surface"], "muted text on surface"),
        ("text", "FFFFFF", "text on white"),
    )
    for key, other, what in checks:
        if contrast(theme[key], other) < 4.5:
            problems.add(
                (*path, "colors", key),
                f"the contrast of {what} is {contrast(theme[key], other):.1f}:1, below the 4.5:1 "
                "needed to read it. Choose a darker primary, text or muted colour, or a lighter "
                "surface.",
            )
    return theme


# ---------------------------------------------------------------- validating the section


def _values_from(node: Any, path: tuple[Any, ...], problems: Any) -> list[tuple[Any, ...]] | None:
    """Value fields as a pivot takes them, or strings like ``Revenue:sum:currency``."""
    from xlpivot.report import _values

    if isinstance(node, str):
        node = [node]
    if isinstance(node, list) and node and all(isinstance(x, str) for x in node):
        out = []
        for i, text in enumerate(node):
            parsed = parse_value(text)
            if parsed is None:
                problems.add(
                    (*path, i), "write a value as Field:function or Field:function:format."
                )
                return None
            out.append(parsed)
        return out
    return _values(node, path, problems)


def parse_value(text: str) -> tuple[Any, ...] | None:
    """``"Revenue:sum:currency"`` as ("Revenue", "sum", "currency"), or None."""
    parts = text.split(":")
    if len(parts) not in (2, 3) or not all(parts):
        return None
    return tuple(parts)


def validate(
    node: Any, path: tuple[Any, ...], sources: set[str], problems: Any
) -> dict[str, Any] | None:
    """Check the ``dashboard`` section and return it cleaned, or None."""
    from xlpivot.report import _keys, _text_list

    clean = _keys(node, path, DASH_KEYS, problems, "the dashboard")
    if clean is None:
        return None
    for key in ("title", "subtitle"):
        if key in clean and not isinstance(clean[key], str):
            problems.add((*path, key), "must be text.")
    if "title" not in clean:
        problems.add(path, "needs a title.")
    for key, low, high in (("columns", 1, 3), ("chart_rows", 8, 40)):
        if key in clean and not (
            isinstance(clean[key], int)
            and not isinstance(clean[key], bool)
            and low <= clean[key] <= high
        ):
            problems.add((*path, key), f"must be a whole number from {low} to {high}.")
    if "hide_pivot_sheet" in clean and not isinstance(clean["hide_pivot_sheet"], bool):
        problems.add((*path, "hide_pivot_sheet"), "must be true or false.")
    only = next(iter(sources)) if len(sources) == 1 else None

    def source_of(item: dict[str, Any], where: tuple[Any, ...]) -> bool:
        src = item.get("source", only)
        if src not in sources:
            found = ", ".join(sorted(sources)) or "none"
            hint = "" if "source" in item else " Name it with source: when there are several."
            problems.add(
                (*where, "source"), f"the source {src!r} is not defined. Sources: {found}.{hint}"
            )
            return False
        item["source"] = src
        return True

    kpis = clean.get("kpis", [])
    if not isinstance(kpis, list):
        problems.add(
            (*path, "kpis"),
            "must be a list of tiles such as {label: Revenue, value: 'Revenue:sum:currency'}.",
        )
        kpis = []
    for i, tile in enumerate(kpis):
        where = (*path, "kpis", i)
        item = _keys(tile, where, KPI_KEYS, problems, "a KPI tile")
        if item is None:
            continue
        kpis[i] = item
        if not isinstance(item.get("label"), str) or not item.get("label"):
            problems.add((*where, "label"), "needs a label, the small text above the number.")
        value = item.get("value")
        parsed = parse_value(value) if isinstance(value, str) else None
        if parsed is None:
            problems.add(
                (*where, "value"),
                "write the value as Field:function or Field:function:format, for example "
                "'Revenue:sum:currency'.",
            )
        elif (
            len(parsed) == 3 and parsed[2] not in _FORMATS and not any(c in parsed[2] for c in "0#")
        ):
            problems.add(
                (*where, "value"),
                f"the format {parsed[2]!r} is not one of {', '.join(sorted(_FORMATS))} or an "
                "Excel number format.",
            )
        else:
            item["value"] = parsed
        for key in ("filter_values", "hide_items"):
            if key in item and not isinstance(item[key], Mapping):
                problems.add(
                    (*where, key),
                    "must be a mapping of a field to its items, for example "
                    "{Entity: [EMEA, APAC]}.",
                )
        source_of(item, where)
    charts = clean.get("charts", [])
    if not isinstance(charts, list):
        problems.add((*path, "charts"), "must be a list of charts.")
        charts = []
    for i, chart in enumerate(charts):
        where = (*path, "charts", i)
        item = _keys(chart, where, CHART_KEYS, problems, "a chart")
        if item is None:
            continue
        charts[i] = item
        if not isinstance(item.get("title"), str):
            problems.add((*where, "title"), "needs a title.")
        kind = str(item.get("type", "column")).replace("_", " ")
        kind = {"clustered bar": "bar", "clustered column": "column"}.get(kind, kind)
        if kind not in KINDS:
            problems.add(
                (*where, "type"), f"must be one of {', '.join(KINDS)}, found {item.get('type')!r}."
            )
        item["type"] = kind
        source_of(item, where)
        for key in ("rows", "columns", "filters"):
            if key in item:
                if isinstance(item[key], str):
                    item[key] = [item[key]]
                _text_list(item[key], (*where, key), problems)
        if not item.get("rows"):
            problems.add(
                where,
                "needs rows: the field whose items are the categories, for example rows: Region.",
            )
        elif isinstance(item["rows"], list) and len(item["rows"]) != 1:
            problems.add(
                (*where, "rows"), "a chart has one row field, so that each item is one category."
            )
        if "values" not in item:
            problems.add(where, "needs values, for example values: 'Revenue:sum'.")
        else:
            values = _values_from(item["values"], (*where, "values"), problems)
            if values is not None:
                item["values"] = values
        for key in (
            "group_dates",
            "sort",
            "sort_by_value",
            "filter_values",
            "hide_items",
            "show_values_as",
        ):
            if key in item and not isinstance(item[key], Mapping):
                problems.add((*where, key), "must be a mapping, for example {Region: descending}.")
    slicers = clean.get("slicers", [])
    if not isinstance(slicers, list):
        problems.add((*path, "slicers"), "must be a list of field names such as [Region, Quarter].")
        slicers = []
    for i, entry in enumerate(slicers):
        where = (*path, "slicers", i)
        if isinstance(entry, str):
            slicer_item: dict[str, Any] | None = {"field": entry}
        else:
            slicer_item = _keys(entry, where, SLICER_KEYS, problems, "a slicer")
        if slicer_item is None:
            continue
        slicers[i] = slicer_item
        if not isinstance(slicer_item.get("field"), str) or not slicer_item.get("field"):
            problems.add((*where, "field"), "needs the field name.")
            continue
        source_of(slicer_item, where)
    if not (kpis or charts):
        problems.add(path, "needs at least one KPI or one chart.")
    clean["kpis"], clean["charts"], clean["slicers"] = kpis, charts, slicers
    return clean


def field_problems(
    section: dict[str, Any],
    path: tuple[Any, ...],
    heads: dict[str, list[str]],
    problems: Any,
) -> None:
    """Check the field names of KPIs, charts and slicers against the loaded sources."""

    def check(name: Any, source: str, where: tuple[Any, ...], extra: tuple[str, ...] = ()) -> None:
        have = heads.get(source)
        if have is None or not isinstance(name, str) or name in have or name in extra:
            return
        lowered = {h.casefold(): h for h in have}
        hint = difflib.get_close_matches(name, have, n=1, cutoff=0.6)
        more = f" Did you mean {hint[0]!r}?" if hint else ""
        if name.casefold() in lowered:
            more = f" Did you mean {lowered[name.casefold()]!r}? Field names are case sensitive."
        problems.add(
            where,
            f"the source {source!r} has no field {name!r}. Fields found: {', '.join(have)}.{more}",
        )

    for i, tile in enumerate(section["kpis"]):
        if isinstance(tile.get("value"), tuple):
            check(tile["value"][0], tile["source"], (*path, "kpis", i, "value"))
        for key in ("filter_values", "hide_items"):
            for name in tile.get(key, {}) if isinstance(tile.get(key), Mapping) else {}:
                check(name, tile["source"], (*path, "kpis", i, key))
    levels: set[str] = set()
    for chart in section["charts"]:
        for field_name in chart.get("group_dates", {}):
            levels |= {f"{lv} ({field_name})" for lv in ("Years", "Quarters", "Months", "Days")}
    for i, chart in enumerate(section["charts"]):
        where = (*path, "charts", i)
        src = chart.get("source")
        for key in ("rows", "columns", "filters"):
            for name in chart.get(key, []) if isinstance(chart.get(key), list) else []:
                check(name, src, (*where, key))
        for item in chart.get("values", []) if isinstance(chart.get("values"), list) else []:
            check(item[0], src, (*where, "values"))
        for key in ("group_dates", "sort", "sort_by_value", "filter_values", "hide_items"):
            for name in chart.get(key, {}) if isinstance(chart.get(key), Mapping) else {}:
                check(name, src, (*where, key))
    for i, slicer in enumerate(section["slicers"]):
        check(
            slicer.get("field"), slicer.get("source"), (*path, "slicers", i, "field"), tuple(levels)
        )
    sliced = {(sl.get("source"), sl.get("field")) for sl in section["slicers"]}
    for i, tile in enumerate(section["kpis"]):
        for key in ("filter_values", "hide_items"):
            chosen = tile.get(key)
            for name in chosen if isinstance(chosen, Mapping) else ():
                if (tile.get("source"), name) in sliced:
                    problems.add(
                        (*path, "kpis", i, key),
                        f"{name!r} is also a slicer. A slicer filters every tile of the source, "
                        f"so a choice on one tile would disagree with it. Remove {name!r} from "
                        "slicers, or leave this choice out and use the slicer.",
                    )
    for i, chart in enumerate(section["charts"]):
        for key in ("filter_values", "hide_items"):
            chosen = chart.get(key)
            for name in chosen if isinstance(chosen, Mapping) else ():
                if (chart.get("source"), name) in sliced:
                    problems.add(
                        (*path, "charts", i, key),
                        f"{name!r} is also a slicer. A slicer filters every chart of the source, "
                        f"so a choice in one chart would disagree with it. Remove {name!r} from "
                        "slicers, or leave this choice out and use the slicer.",
                    )


# ---------------------------------------------------------------- building


def _choice_key(tile: dict[str, Any]) -> tuple[Any, ...]:
    """What a tile filters on, as a hashable key: tiles with the same key share a pivot."""
    return tuple(
        (key, tuple((name, tuple(map(str, items))) for name, items in sorted(tile[key].items())))
        for key in ("filter_values", "hide_items")
        if tile.get(key)
    )


def _chosen_items(
    tile: dict[str, Any], heads: list[str], table: list[list[Any]]
) -> dict[str, list[Any]]:
    """The items a tile keeps in each field it filters: chosen ones, or all but the hidden."""
    from xlpivot.selection import _same, distinct

    out: dict[str, list[Any]] = {
        name: list(items) for name, items in (tile.get("filter_values") or {}).items()
    }
    for name, hidden in (tile.get("hide_items") or {}).items():
        if name in heads:
            column = distinct(
                [row[heads.index(name)] for row in table if heads.index(name) < len(row)]
            )
            out[name] = [v for v in column if not any(_same(v, h) for h in hidden)]
    return out


def _cardinality(heads: list[str], table: list[list[Any]]) -> str:
    """The field with the fewest distinct values (at least one row field is needed)."""
    best, best_n = heads[0], None
    for j, head in enumerate(heads):
        seen = {row[j] for row in table if j < len(row)}
        if best_n is None or 1 <= len(seen) < best_n:
            best, best_n = head, max(len(seen), 1)
    return best


def _hex_fill(color: str) -> PatternFill:
    return PatternFill("solid", start_color=color, end_color=color)


def _merge(
    ws: Any, box: tuple[int, int, int, int], fill: str | None = None, border: str | None = None
) -> Any:
    c0, r0, c1, r1 = box
    if (c0, r0) != (c1, r1):
        ws.merge_cells(start_row=r0, start_column=c0, end_row=r1, end_column=c1)
    side = Side(style="thin", color=border) if border else None
    for r in range(r0, r1 + 1):
        for c in range(c0, c1 + 1):
            cell = ws.cell(r, c)
            if fill:
                cell.fill = _hex_fill(fill)
            if side:
                cell.border = Border(
                    left=side if c == c0 else None,
                    right=side if c == c1 else None,
                    top=side if r == r0 else None,
                    bottom=side if r == r1 else None,
                )
    return ws.cell(r0, c0)


def style_data_table(ws: Any, source: str, n_cols: int, n_rows: int) -> None:
    """Make a data sheet an Excel table with banded rows, a filter button and number formats."""
    name = re.sub(r"\W", "_", source)
    if not re.match(r"[A-Za-z_]", name):
        name = f"t_{name}"
    ref = f"A1:{get_column_letter(n_cols)}{max(n_rows + 1, 2)}"
    table = Table(displayName=f"{name}_table", ref=ref)
    table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    ws.add_table(table)
    for col in range(1, n_cols + 1):
        numbers = [ws.cell(r, col).value for r in range(2, min(n_rows + 2, 60))]
        cells = [v for v in numbers if v is not None]
        if cells and all(isinstance(v, (int, float)) and not isinstance(v, bool) for v in cells):
            fmt = "#,##0" if all(float(v).is_integer() for v in cells) else "#,##0.00"
            for r in range(2, n_rows + 2):
                if ws.cell(r, col).number_format == "General":
                    ws.cell(r, col).number_format = fmt


def build(
    wb: Any,
    top: dict[str, Any],
    data_sheets: dict[str, Any],
    heads: dict[str, list[str]],
    tables: dict[str, tuple[list[list[Any]], list[int]]],
    dash: Any,
    pivots_ws: Any,
    theme: dict[str, Any],
    problems: Any,
) -> list[PivotInfo]:
    """Fill the Dashboard sheet ``dash`` and the pivot sheet ``pivots_ws``."""
    section = top["dashboard"]
    path: tuple[Any, ...] = ("dashboard",)
    infos: list[PivotInfo] = []
    next_row = [3]

    def place(filters: int = 0) -> str:
        row = next_row[0] + (filters + 1 if filters else 0)
        return f"A{max(row, 3)}"

    def heading(text: str, at: str, filters: int = 0) -> None:
        # above the filter rows, which sit between the heading and the pivot
        ws_row = int(re.sub(r"\D", "", at)) - 1 - (filters + 1 if filters else 0)
        cell = pivots_ws.cell(max(ws_row, 1), 1, text)
        cell.data_type = "s"
        cell.font = Font(bold=True, size=10, color=theme["muted"])

    def after(info: PivotInfo) -> None:
        next_row[0] = range_boundaries(info.location)[3] + 4

    # A grouped date is grouped in the cache, and every pivot of the source carries the same
    # group, used or not, so that all of them share one cache and one slicer reaches them all.
    source_group: dict[str, dict[str, Any]] = {}
    for i, chart in enumerate(section["charts"]):
        grouped = chart.get("group_dates")
        if not grouped:
            continue
        known = source_group.setdefault(chart["source"], {})
        for grouped_field, asked in grouped.items():
            if known and grouped_field not in known:
                problems.fail(
                    (*path, "charts", i, "group_dates"),
                    f"the source {chart['source']!r} is grouped in another chart by "
                    f"{', '.join(known)}. One source can group one date field, so that all its "
                    "charts share one pivot cache and the slicers reach every chart.",
                )
            # the cache holds the levels of every chart, so that they share it
            wanted = {str(x).lower() for x in (*known.get(grouped_field, ()), *asked)}
            known[grouped_field] = check_levels(grouped_field, sorted(wanted))
    # the pivots behind the KPI tiles: one for each source
    kpi_pivot: dict[tuple[str, Any, Any, Any], PivotInfo] = {}
    by_group: dict[tuple[str, Any], list[int]] = {}
    for i, tile in enumerate(section["kpis"]):
        by_group.setdefault((tile["source"], _choice_key(tile)), []).append(i)
    counter: dict[str, int] = {}
    for (source, choice), indexes in by_group.items():
        values: list[tuple[Any, ...]] = []
        for i in indexes:
            spec = section["kpis"][i]["value"]
            if spec not in values:
                values.append(spec)
        safe = re.sub(r"\W", "_", source)
        chosen = _chosen_items(section["kpis"][indexes[0]], heads[source], tables[source][0])
        for start in range(0, len(values), 10):
            chunk = values[start : start + 10]
            counter[source] = counter.get(source, 0) + 1
            at = place(len(chosen))
            heading(f"KPI values from {source}", at, len(chosen))
            try:
                info = add(
                    data_sheets[source],
                    target=pivots_ws[at],
                    name=f"KPI_{safe}_{counter[source]}",
                    rows=[_cardinality(heads[source], tables[source][0])],
                    filters=list(chosen),
                    filter_values=chosen or None,
                    values=chunk,
                    **_unused_group(source_group, source),
                )
            except PivotError as why:
                problems.fail((*path, "kpis"), str(why))
            infos.append(info)
            after(info)
            for v in chunk:
                kpi_pivot[(source, choice, v[0], v[1])] = info
    for tile in section["kpis"]:
        tile["_info"] = kpi_pivot[
            (tile["source"], _choice_key(tile), tile["value"][0], tile["value"][1])
        ]
    for i, chart in enumerate(section["charts"]):
        where = (*path, "charts", i)
        options: dict[str, Any] = {
            k: (dict(v) if isinstance(v, Mapping) else v)
            for k, v in chart.items()
            if k
            in (
                "group_dates",
                "sort",
                "sort_by_value",
                "filter_values",
                "hide_items",
                "show_values_as",
                "subtotals",
            )
        }
        if "show_values_as" in options:
            from xlpivot.report import _show_as

            options["show_values_as"] = _show_as(options["show_values_as"], chart["values"])
        filters = chart.get("filters", [])
        chart_rows, chart_columns = chart["rows"], chart.get("columns", [])
        grouping: dict[str, Any] = {}
        if chart.get("group_dates"):
            (date_field, asked), *_ = chart["group_dates"].items()
            own = check_levels(date_field, asked)
            if own == source_group[chart["source"]][date_field]:
                grouping = {}  # the chart has every level of the cache: the plain form
            else:
                # the cache has more levels than this chart draws: the pivot keeps them in the
                # cache and shows only its own
                shown = [level_name(lv, date_field) for lv in outer_first(own)]

                def swap(
                    axis: list[str], shown: list[str] = shown, name: str = date_field
                ) -> list[str]:
                    return [x for f in axis for x in (shown if f == name else [f])]

                chart_rows, chart_columns = swap(list(chart_rows)), swap(list(chart_columns))
                options.pop("group_dates")
                grouping = {"group_dates": source_group[chart["source"]], "group_unused": True}
        else:
            grouping = _unused_group(source_group, chart["source"])
        at = place(len(filters))
        heading(chart["title"], at, len(filters))
        try:
            info = add(
                data_sheets[chart["source"]],
                target=pivots_ws[at],
                name=f"Chart{i + 1}",
                rows=chart_rows,
                columns=chart_columns,
                filters=filters,
                values=chart["values"],
                **grouping,
                **options,
            )
        except PivotError as why:
            problems.fail(where, str(why))
        infos.append(info)
        chart["_info"] = info
        after(info)
    problems.raise_if_any()

    # ---- the dashboard sheet
    dash.sheet_view.showGridLines = False
    dash.sheet_properties.tabColor = theme["primary"]
    dash.column_dimensions["A"].width = 2
    for n in range(GRID):
        dash.column_dimensions[get_column_letter(2 + n)].width = GRID_WIDTH
    dash.column_dimensions[get_column_letter(GRID + 2)].width = 2
    last = GRID + 1
    title = _merge(dash, (2, 1, last, 2), fill=theme["primary"])
    title.value = section["title"]
    title.data_type = "s"
    title.font = Font(bold=True, size=22, color="FFFFFF")
    title.alignment = Alignment(vertical="center", indent=1)
    dash.row_dimensions[1].height = 24
    dash.row_dimensions[2].height = 24
    row = 3
    sub = _merge(dash, (2, row, last - 7, row))
    sub.value = section.get("subtitle", "")
    sub.data_type = "s"
    sub.font = Font(size=12, color=theme["muted"])
    sub.alignment = Alignment(vertical="center", indent=1)
    built = _merge(dash, (last - 6, row, last, row))
    built.value = f"Built on {dt.date.today().isoformat()}"
    built.data_type = "s"
    built.font = Font(size=10, color=theme["muted"])
    built.alignment = Alignment(horizontal="right", vertical="center")
    dash.row_dimensions[row].height = 22
    row += 2

    cached: dict[str, Any] = {}
    kpis = section["kpis"]
    if kpis:
        per_row = min(len(kpis), 6)
        span = GRID // per_row
        for i, tile in enumerate(kpis):
            col = 2 + (i % per_row) * span
            top_row = row + (i // per_row) * 4
            box = (col, top_row, col + span - 1, top_row)
            label = _merge(dash, box, fill=theme["surface"], border=theme["accent"])
            label.value = tile["label"]
            label.data_type = "s"
            label.font = Font(size=10, color=theme["muted"])
            label.alignment = Alignment(horizontal="left", vertical="center", indent=1)
            value_box = (col, top_row + 1, col + span - 1, top_row + 2)
            cell = _merge(dash, value_box, fill=theme["surface"], border=theme["accent"])
            kpi_info: PivotInfo = tile["_info"]
            field_, fn = tile["value"][0], tile["value"][1]
            caption = next(
                c for c in kpi_info.value_fields if c.endswith(f" of {field_}") and _matches(c, fn)
            )
            c0 = range_boundaries(kpi_info.value_fields[caption][0])[0]
            r_tot = range_boundaries(kpi_info.grand_total_row or kpi_info.location)[1]
            holder = pivots_ws.cell(r_tot, c0)
            anchor = kpi_info.location.split(":")[0]
            escaped = caption.replace('"', '""')
            cell.value = (
                f"=GETPIVOTDATA(\"{escaped}\",'{pivots_ws.title}'!${anchor[0]}${anchor[1:]})"
            )
            cell.number_format = holder.number_format
            cell.font = Font(bold=True, size=24, color=theme["primary"])
            cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
            cached[cell.coordinate] = holder.value
            dash.row_dimensions[top_row].height = 20
        rows_used = ((len(kpis) - 1) // per_row + 1) * 4
        row += rows_used
    wb.__dict__.setdefault("_xlpivot_kpis", {})[dash.title] = cached

    # slicers
    slicers = section["slicers"]
    slicer_plan: list[tuple[dict[str, Any], PivotInfo, list[PivotInfo]]] = []
    for slicer in slicers:
        src = slicer["source"]
        same = [i for i in infos if i.name and _source_of(pivots_ws, i) == src]
        first = next((i for i in same if _has_field(pivots_ws, i, slicer["field"])), None)
        if first is None:
            problems.fail(
                (*path, "slicers"),
                f"no chart or KPI of the source {src!r} can use the field {slicer['field']!r} "
                "for a slicer. Date levels such as 'Months (Date)' work when a chart groups "
                "that date.",
            )
        assert first is not None
        lead: PivotInfo = first
        together = [i for i in same if i is not lead and _same_cache(pivots_ws, i, lead)]
        slicer_plan.append((slicer, lead, together))
    if slicer_plan:
        head = _merge(dash, (2, row, last, row))
        head.value = "Filters"
        head.data_type = "s"
        head.font = Font(bold=True, size=11, color=theme["text"])
        row += 1
        width_cols = max(4, GRID // max(len(slicer_plan), 1) if len(slicer_plan) <= 6 else 4)
        width_cols = min(width_cols, 6)
        col = 2
        for slicer, first, together in slicer_plan:
            if col + width_cols - 1 > last:
                col, row = 2, row + 9
            px = width_cols * (GRID_WIDTH * _PX_PER_CHAR + 5) - 10
            add_slicer(
                dash,
                first,
                slicer["field"],
                anchor=f"{get_column_letter(col)}{row}",
                connect=together,
                caption=slicer.get("caption"),
                width=px / _PX_PER_CM,
                height=4.4,
            )
            col += width_cols
        row += 10

    # charts
    per_row = section.get("columns", 2)
    span = GRID // per_row
    rows_high = section.get("chart_rows", 16)
    row_px = 20
    for i, chart in enumerate(section["charts"]):
        col = 2 + (i % per_row) * span
        top_row = row + (i // per_row) * (rows_high + 1)
        width_px = span * (GRID_WIDTH * _PX_PER_CHAR + 5) - 12
        chart_options: dict[str, Any] = {k: v for k, v in chart.items() if k in CHART_OPTION_KEYS}
        chart_options.setdefault("colors", theme["series"])
        chart_options.setdefault("font_size", 10)
        try:
            add_chart(
                dash,
                chart["_info"],
                kind=chart["type"],
                anchor=f"{get_column_letter(col)}{top_row}",
                title=chart["title"],
                width=width_px / _PX_PER_CM,
                height=(rows_high * row_px - 8) / _PX_PER_CM,
                **chart_options,
            )
            _fill_cells(dash, col, top_row, span, rows_high)
        except PivotError as why:
            problems.fail((*path, "charts", i), str(why))
    if section["charts"]:
        row += ((len(section["charts"]) - 1) // per_row + 1) * (rows_high + 1)
    problems.raise_if_any()

    # links and the print setup
    row += 1
    links = [PIVOT_SHEET] if not section.get("hide_pivot_sheet") else []
    links += list(data_sheets)
    col = 2
    for name in links:
        cell = dash.cell(row, col)
        cell.value = name
        cell.data_type = "s"
        cell.hyperlink = f"#'{name}'!A1"
        cell.font = Font(size=10, color=theme["primary"], underline="single")
        col += 3
    dash.print_area = f"A1:{get_column_letter(last + 1)}{row}"
    dash.page_setup.orientation = "landscape"
    dash.page_setup.fitToWidth = 1
    dash.page_setup.fitToHeight = 1
    dash.sheet_properties.pageSetUpPr = (
        dash.sheet_properties.pageSetUpPr
        or __import__(
            "openpyxl.worksheet.properties", fromlist=["PageSetupProperties"]
        ).PageSetupProperties()
    )
    dash.sheet_properties.pageSetUpPr.fitToPage = True
    dash.print_options.horizontalCentered = True
    pivots_ws.sheet_properties.tabColor = theme["muted"]
    if section.get("hide_pivot_sheet"):
        pivots_ws.sheet_state = "hidden"
    wb.active = 0
    return infos


def _fill_cells(ws: Any, col: int, top: int, span: int, rows: int) -> None:
    """Anchor the chart just added to its grid cells, so it fills them on any platform."""
    from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, TwoCellAnchor

    chart = ws._charts[-1]
    chart.anchor = TwoCellAnchor(
        editAs="oneCell",
        _from=AnchorMarker(col=col - 1, row=top - 1, colOff=0, rowOff=0),
        to=AnchorMarker(col=col - 2 + span, row=top - 2 + rows, colOff=430000, rowOff=114300),
    )


def _unused_group(groups: dict[str, dict[str, Any]], source: str) -> dict[str, Any]:
    return {"group_dates": groups[source], "group_unused": True} if source in groups else {}


def _matches(caption: str, function: str) -> bool:
    names = {"sum": "Sum", "count": "Count", "average": "Average", "min": "Min", "max": "Max"}
    return caption.startswith(names.get(function, function.capitalize()) + " of ")


def _source_of(ws: Any, info: PivotInfo) -> str:
    for p in ws._pivots:
        if p.name == info.name:
            return str(p.cache.source.sheet)
    return ""


def _has_field(ws: Any, info: PivotInfo, field: str) -> bool:
    for p in ws._pivots:
        if p.name == info.name:
            return field in [str(h) for h in p.cache.source.headers]
    return False


def _same_cache(ws: Any, a: PivotInfo, b: PivotInfo) -> bool:
    caches = {p.name: id(p.cache) for p in ws._pivots}
    return caches.get(a.name) == caches.get(b.name)


# ---------------------------------------------------------------- cached values of the tiles


def write_cached_values(path: str, sheet_cells: dict[str, dict[str, Any]]) -> None:
    """Store the last result next to each KPI formula, as Excel does when it saves."""
    from xlpivot.slicers import _attr, _rels, replace_package

    with zipfile.ZipFile(path) as z:
        order = z.namelist()
        parts = {n: z.read(n) for n in order}
    workbook = parts["xl/workbook.xml"].decode()
    rels = _rels(parts, "xl/workbook.xml")
    part_of = {
        _attr(tag, "name"): rels[_attr(tag, "r:id") or ""][1]
        for tag in re.findall(r"<sheet\b[^>]*>", workbook)
    }
    for title, cells in sheet_cells.items():
        part = part_of[title]
        xml = parts[part].decode()
        for ref, value in cells.items():
            if isinstance(value, bool) or not isinstance(value, (int, float)):
                continue
            text = f"{value:.16g}"
            pattern = re.compile(rf'(<c r="{ref}"[^>]*>)(<f>.*?</f>)(<v></v>|<v\s*/>)', re.DOTALL)
            xml = pattern.sub(rf"\g<1>\g<2><v>{text}</v>", xml, count=1)
        parts[part] = xml.encode()
    replace_package(path, order, parts)


# One formula is at most 8192 characters in Excel. The sheet name is either quoted or has no
# space, quote or bang, so no text can be matched two ways.
MAX_FORMULA = 8192
GETPIVOT = re.compile(
    r'GETPIVOTDATA\("((?:[^"]|"")*)",\s*(?:\'((?:[^\']|\'\')+)\'|([^\s\'!]+))'
    r"!\$?([A-Z]+)\$?(\d+)\)"
)
_CELL = re.compile(rb'(<c r="[A-Z]+\d+"[^<>]*>)<f>([^<]{1,%d})</f><v>[^<]*</v>' % MAX_FORMULA)


def tile_target(formula: str) -> tuple[str, str, str] | None:
    """(caption, sheet, anchor) of a formula that is one GETPIVOTDATA, else None."""
    if len(formula) > MAX_FORMULA or not formula.startswith("GETPIVOTDATA("):
        return None
    found = GETPIVOT.fullmatch(formula)
    if not found:
        return None
    sheet = found.group(2).replace("''", "'") if found.group(2) is not None else found.group(3)
    return found.group(1).replace('""', '"'), sheet, found.group(4) + found.group(5)


def update_tiles(xml: bytes, refreshed: list[tuple[str, str, Any]]) -> bytes:
    """Give each GETPIVOTDATA tile of a sheet the value its refreshed pivot now shows.

    ``refreshed`` lists (sheet name, new location, worksheet with the new values) for every
    pivot that was rebuilt. A tile that reads another pivot is left as it is.
    """

    def value(match: re.Match[bytes]) -> bytes:
        target = tile_target(html.unescape(match.group(2).decode("utf-8", "replace")))
        if target is None:
            return match.group(0)
        caption, sheet, anchor = target
        for name, location, ws in refreshed:
            if name != sheet or location.split(":")[0] != anchor:
                continue
            c0, r0, c1, r1 = range_boundaries(location)
            for column in range(c0, c1 + 1):
                if any(ws.cell(r, column).value == caption for r in (r0, r0 + 1)):
                    number = ws.cell(r1, column).value
                    if isinstance(number, (int, float)) and not isinstance(number, bool):
                        text = f"{number:.16g}".encode()
                        return (
                            match.group(1) + b"<f>" + match.group(2) + b"</f><v>" + text + b"</v>"
                        )
        return match.group(0)

    return _CELL.sub(value, xml)


__all__ = ["THEMES", "build", "contrast", "resolve_theme", "validate"]
