"""The pivot request as plain data, and the checks that need no workbook."""

from __future__ import annotations

import difflib
import re
from collections.abc import Mapping, Sequence
from dataclasses import dataclass
from typing import Any

from xlpivot.errors import PivotValidationError, UnsupportedPivotFeature
from xlpivot.grouping import check_levels, level_name, outer_first
from xlpivot.selection import clean_mapping

SUPPORTED_AGGREGATIONS = ("sum", "count", "average", "min", "max")
DEFAULT_STYLE = "PivotStyleLight16"
MAX_ROW_FIELDS = 6
MAX_COLUMN_FIELDS = 2
MAX_VALUE_FIELDS = 10

# Excel names these data fields "Sum of Revenue", "Count of Revenue", and so on.
CAPTIONS = {
    "sum": "Sum",
    "count": "Count",
    "average": "Average",
    "min": "Min",
    "max": "Max",
}

# Named number formats. "currency" takes its symbol from the currency_symbol argument.
NUMBER_FORMATS = {
    "number": "#,##0",
    "number2": "#,##0.00",
    "percent": "0.0%",
}

_SHORTCUTS = ("currency", "number", "number2", "percent")

_STYLE = re.compile(r"^PivotStyle(Light|Medium|Dark)(\d{1,2})$", re.IGNORECASE)

# Aggregations Excel has but xlpivot does not write. Each one is named in the error.
_KNOWN_UNSUPPORTED_AGGREGATIONS = ("product", "countnums", "stddev", "stddevp", "var", "varp")


@dataclass(frozen=True)
class PivotSpec:
    """What the caller asked for, checked before anything is written."""

    name: str
    rows: tuple[str, ...]
    columns: tuple[str, ...]
    values: tuple[tuple[str, str], ...]
    filters: tuple[str, ...]
    formats: tuple[str | None, ...] = ()  # one number format per value field, or None
    group: tuple[str, tuple[str, ...]] | None = None  # (date field, levels) when grouped
    shows: tuple[str | None, ...] = ()  # "Show values as" of each value field, or None
    grand_total_row: bool = True
    grand_total_column: bool = True
    no_subtotals: frozenset[str] = frozenset()  # fields whose subtotal is turned off
    values_on_rows: bool = False
    layout: str = "compact"
    classic: bool = False
    repeat_labels: bool = False
    subtotal_position: str = "top"
    style: str = DEFAULT_STYLE
    captions: tuple[str, ...] = ()  # value captions read from a file, when not the default
    row_header: str = "Row Labels"
    column_header: str = "Column Labels"
    sorts: tuple[tuple[str, str, bool], ...] = ()  # (field, "ascending"/"descending", by value)
    selected: tuple[tuple[str, tuple[Any, ...]], ...] = ()  # filter field -> chosen items
    hidden: tuple[tuple[str, tuple[Any, ...]], ...] = ()  # row/column field -> hidden items

    def sort_of(self, field: str) -> tuple[str, bool] | None:
        for f, order, by_value in self.sorts:
            if f == field:
                return order, by_value
        return None

    def subtotal(self, field: str) -> bool:
        return field not in self.no_subtotals

    def fields(self) -> tuple[str, ...]:
        """Every source field the pivot uses, in the order given, without repeats."""
        seen: dict[str, None] = {}
        for field in (*self.rows, *self.columns, *self.filters, *(f for f, _ in self.values)):
            seen.setdefault(field, None)
        return tuple(seen)

    def data_caption(self, field: str, aggregation: str) -> str:
        return f"{CAPTIONS[aggregation]} of {field}"

    def caption(self, k: int) -> str:
        """The caption of value field number ``k``."""
        if self.captions:
            return self.captions[k]
        return self.data_caption(*self.values[k])


def _check_style(style: Any) -> str:
    """Check a pivot style name, in any case, and return it spelled the way Excel does."""
    match = _STYLE.match(style) if isinstance(style, str) else None
    if match and 1 <= int(match.group(2)) <= 28:
        return f"PivotStyle{match.group(1).capitalize()}{int(match.group(2))}"
    raise PivotValidationError(
        f"Unknown pivot style {style!r}. Use a built-in name such as {DEFAULT_STYLE}, "
        "from PivotStyleLight1 to PivotStyleLight28, PivotStyleMedium1 to PivotStyleMedium28, "
        "or PivotStyleDark1 to PivotStyleDark28."
    )


def resolve_format(fmt: Any, currency_symbol: str = "$") -> str | None:
    """Turn a shortcut name or an Excel format string into the format string to write."""
    if fmt is None:
        return None
    if isinstance(fmt, Mapping):
        unknown = set(fmt) - {"number_format"}
        if unknown:
            raise PivotValidationError(f"Unknown value option {sorted(unknown)[0]!r}.")
        fmt = fmt.get("number_format")
        if fmt is None:
            return None
    if not isinstance(fmt, str) or not fmt.strip():
        raise PivotValidationError(f"A number format must be a non-empty string. Found {fmt!r}.")
    if any(ord(ch) < 32 for ch in fmt) or len(fmt) > 255:
        raise PivotValidationError("The number format holds a control character or is too long.")
    shortcut = fmt.strip().lower()
    if shortcut != "general" and shortcut not in _SHORTCUTS:
        problem = _format_problem(fmt)
        if problem:
            squashed = re.sub(r"[^a-z0-9]", "", shortcut)
            near = difflib.get_close_matches(squashed, _SHORTCUTS, n=1, cutoff=0.6)
            hint = f" Did you mean {near[0]!r}?" if near else ""
            raise PivotValidationError(
                f"{fmt!r} is not a number format shortcut, and as an Excel format it {problem}. "
                f"The shortcuts are {', '.join(_SHORTCUTS)}. "
                f"Otherwise pass a numeric Excel format such as '#,##0.00'.{hint}"
            )
    fmt = shortcut if shortcut in _SHORTCUTS else fmt
    if fmt == "currency":
        check_currency_symbol(currency_symbol)
        return f'"{currency_symbol}"#,##0.00'
    return NUMBER_FORMATS.get(fmt, fmt)


_QUOTED = re.compile(r'"[^"]*"|\[[^\]]*\]|\\.|_.|\*.')
_EXPONENT = re.compile(r"E[+-]", re.IGNORECASE)
_DATE_CODES = re.compile(r"[ymdhs]|AM/PM|A/P", re.IGNORECASE)


def _format_problem(fmt: str) -> str | None:
    """Why an Excel format string is not a numeric format, or None when it looks fine.

    Text in double quotes, anything in square brackets and escaped characters are ignored.
    """
    if fmt.strip() == "@":
        return "is the text format, so the totals would show as text"
    bare = _EXPONENT.sub("", re.sub("General", "", _QUOTED.sub("", fmt), flags=re.IGNORECASE))
    if _DATE_CODES.search(bare):
        return "holds date or time codes, so the totals would show as dates"
    if re.search(r"[A-Za-z]", bare):
        return "holds letters outside double quotes, which Excel shows as text"
    return None


def _value_items(values: Any) -> list[tuple[str, Any, Any]]:
    """The value fields as (field, aggregation, number format) triples."""
    shape = (
        "values must be a dict such as {'Revenue': 'sum'} or {'Revenue': ('sum', 'currency')}, "
        "or a list such as [('Revenue', 'sum'), ('Revenue', 'count', 'number')]."
    )
    out: list[tuple[str, Any, Any]] = []
    if isinstance(values, Mapping):
        for field, spec in values.items():
            if isinstance(spec, (tuple, list)):
                if len(spec) not in (1, 2):
                    raise PivotValidationError(shape)
                out.append((field, spec[0], spec[1] if len(spec) == 2 else None))
            else:
                out.append((field, spec, None))
        return out
    if isinstance(values, (list, tuple)) and all(
        isinstance(v, (tuple, list)) and len(v) in (2, 3) for v in values
    ):
        return [(v[0], v[1], v[2] if len(v) == 3 else None) for v in values]
    raise PivotValidationError(shape)


SHOW_VALUES_AS = ("percent_of_total", "percent_of_column", "percent_of_row")
SHOW_XML = {
    "percent_of_total": "percentOfTotal",
    "percent_of_column": "percentOfCol",
    "percent_of_row": "percentOfRow",
}


def _expand_group(
    request: Any,
    rows: Sequence[str],
    columns: Sequence[str],
    filters: Sequence[str],
    layout: Any,
    classic: Any,
    sort: Any,
    sort_by_value: Any,
    allow_unused: bool = False,
) -> tuple[list[str], list[str], tuple[str, tuple[str, ...]]]:
    """Replace a grouped date field in rows or columns by its level fields, years first."""
    if not isinstance(request, Mapping) or not request:
        raise PivotValidationError(
            "group_dates must be a dict such as {'Date': ['years', 'months']}."
        )
    if len(request) > 1:
        raise UnsupportedPivotFeature("grouping more than one date field")
    ((field, levels),) = request.items()
    chosen = check_levels(field, levels)
    if field in filters:
        raise UnsupportedPivotFeature("a grouped date field as a filter field")
    if field not in rows and field not in columns:
        if allow_unused:  # the group stays in the cache, so the pivot can share it
            return list(rows), list(columns), (field, chosen)
        raise PivotValidationError(
            f"group_dates names {field!r}, which is not a row or column field."
        )
    if str(layout).lower() != "compact" or classic:
        raise UnsupportedPivotFeature(
            "grouped dates in the outline, tabular and classic layouts",
            "Use the compact layout.",
        )
    if any(field in (sort or {}) or field in (sort_by_value or {}) for _ in (0,)):
        raise UnsupportedPivotFeature("sorting a grouped date field")
    names = [level_name(level, field) for level in outer_first(chosen)]

    def swap(axis: Sequence[str]) -> list[str]:
        out: list[str] = []
        for f in axis:
            out.extend(names if f == field else [f])
        return out

    new_rows, new_columns = swap(rows), swap(columns)
    for axis, before, after, limit in (
        ("row", rows, new_rows, MAX_ROW_FIELDS),
        ("column", columns, new_columns, 2),
    ):
        if len(after) > limit:
            others = [f for f in before if f != field] or ["another field"]
            words = {1: "one", 2: "two", 3: "three", 4: "four", 5: "five", 6: "six", 7: "seven"}
            shown = [lv.capitalize() for lv in outer_first(chosen)]
            made = ", ".join(shown)
            flat = ", ".join(
                shown_name for f in before for shown_name in (shown if f == field else [f])
            )
            raise UnsupportedPivotFeature(
                f"more than {words[limit]} {axis} fields",
                message=(
                    f"group_dates turns {field!r} into {words.get(len(chosen), len(chosen))} "
                    f"fields ({made}), so the {axis}s have {words.get(len(after), len(after))} "
                    f"fields: {flat}. xlpivot supports at most {words[limit]} {axis} fields. "
                    f"Use fewer levels or move {others[0]!r} to the "
                    f"{'columns' if axis == 'row' else 'rows'}."
                ),
            )
    return new_rows, new_columns, (field, chosen)


def _shows(request: Any, pairs: list[tuple[str, str]]) -> list[str | None]:
    """Resolve ``show_values_as`` into one option (or None) for each value field."""
    out: list[str | None] = [None] * len(pairs)
    if request is None:
        return out
    if not isinstance(request, Mapping):
        raise PivotValidationError(
            "show_values_as must be a dict such as {'Revenue': 'percent_of_total'}."
        )
    for key, option in request.items():
        if isinstance(key, tuple) and len(key) == 2:
            where = [i for i, p in enumerate(pairs) if p == (key[0], str(key[1]).lower())]
        else:
            where = [i for i, p in enumerate(pairs) if p[0] == key]
        if not where:
            raise PivotValidationError(f"show_values_as names {key!r}, which is not a value field.")
        if len(where) > 1:
            raise PivotValidationError(
                f"{key!r} is used more than once in values. Name it as a pair, for example "
                f"show_values_as={{({key!r}, 'sum'): 'percent_of_total'}}."
            )
        if isinstance(option, str) and option.lower() in ("normal", "none"):
            continue
        out[where[0]] = _word("show_values_as", option, SHOW_VALUES_AS)
    return out


def check_layout(
    rows: Sequence[object],
    columns: Sequence[object],
    n_values: int,
    filters: Sequence[object],
    values_on_rows: bool = False,
    layout: str = "compact",
    classic: bool = False,
) -> None:
    """Refuse a shape of pivot that has not been compared with a pivot made by Excel."""
    if len(rows) > MAX_ROW_FIELDS:
        raise UnsupportedPivotFeature(
            f"more than {MAX_ROW_FIELDS} row fields", f"Use at most {MAX_ROW_FIELDS} row fields."
        )
    if len(columns) > MAX_COLUMN_FIELDS:
        raise UnsupportedPivotFeature(
            f"more than {MAX_COLUMN_FIELDS} column fields",
            f"Use at most {MAX_COLUMN_FIELDS} column fields.",
        )
    if n_values > MAX_VALUE_FIELDS:
        raise UnsupportedPivotFeature(
            f"more than {MAX_VALUE_FIELDS} value fields",
            f"Use at most {MAX_VALUE_FIELDS} values.",
        )
    if values_on_rows and (not rows or n_values < 2):
        raise UnsupportedPivotFeature(
            "values_on_rows with no row field or with one value field",
            "Use values_on_rows with at least one row field and two or more value fields.",
        )
    if classic and not rows:
        raise UnsupportedPivotFeature(
            "the classic layout without a row field", "Use at least one row field."
        )
    if values_on_rows and layout != "compact" and (len(columns) > 1 or n_values != 2 or filters):
        raise UnsupportedPivotFeature(
            "values_on_rows with the outline, tabular or classic layout, with more than one "
            "column field, a filter field, or other than two value fields",
            "Use two value fields, at most one column field and no filter field, or use the "
            "compact layout.",
        )
    if not rows and (not columns or n_values > 1):
        raise UnsupportedPivotFeature(
            "no row fields without a column field, or with several values",
            "Use at least one row field, or one column field with a single value field.",
        )


_ORDERS = {
    "ascending": "ascending",
    "asc": "ascending",
    "descending": "descending",
    "desc": "descending",
}


def check_currency_symbol(symbol: Any) -> None:
    if (
        not isinstance(symbol, str)
        or not symbol.strip()
        or len(symbol) > 10
        or any(ord(ch) < 32 or ch == '"' for ch in symbol)
    ):
        raise PivotValidationError(
            "The currency symbol must be non-empty plain text of up to 10 characters, "
            f"without quotes. Found {symbol!r}."
        )


def check_flag(name: str, value: Any) -> bool:
    """An on/off option must be True or False (or numpy's bool), never another kind of value."""
    if isinstance(value, bool) or (
        type(value).__module__ == "numpy" and type(value).__name__ in ("bool_", "bool")
    ):
        return bool(value)
    raise PivotValidationError(f"{name} must be True or False. Found {value!r}.")


def _word(name: str, value: Any, allowed: Sequence[str]) -> str:
    """A keyword option in any case, returned in lower case."""
    if isinstance(value, str) and value.lower() in allowed:
        return value.lower()
    names = " or ".join(repr(a) for a in allowed)
    raise PivotValidationError(f"{name} must be {names}. Found {value!r}.")


def _sorts(
    by_name: Mapping[str, str] | None,
    by_value: Mapping[str, str] | None,
    rows: Sequence[str],
    columns: Sequence[str],
    n_values: int,
) -> tuple[tuple[str, str, bool], ...]:
    """Check the sort requests. Only sorts Excel for Mac has been checked against are allowed."""
    out: list[tuple[str, str, bool]] = []
    for label, request, flag in (("sort", by_name, False), ("sort_by_value", by_value, True)):
        if request is None:
            continue
        if not isinstance(request, Mapping):
            raise PivotValidationError(
                f"{label} must be a dict of field name to 'ascending' or 'descending'."
            )
        for field, order in request.items():
            key = order.lower() if isinstance(order, str) else order
            if key not in _ORDERS:
                raise PivotValidationError(
                    f"{label} for {field!r} must be 'ascending' or 'descending'. Found {order!r}."
                )
            if field not in (*rows, *columns):
                raise PivotValidationError(
                    f"{label} names {field!r}, which is not a row or column field."
                )
            if flag and (list(rows) != [field] or columns or n_values != 1):
                raise PivotValidationError(
                    "Sorting by value needs one row field, no column fields and one value field. "
                    "Sort by name instead."
                )
            out.append((field, _ORDERS[key], flag))
    names = [f for f, _, _ in out]
    both = sorted({f for f in names if names.count(f) > 1})
    if both:
        raise PivotValidationError(
            f"{both[0]!r} is sorted twice. Use sort or sort_by_value, not both."
        )
    return tuple(out)


def build_spec(
    *,
    name: str,
    rows: Sequence[str],
    columns: Sequence[str] = (),
    values: Mapping[str, Any] | Sequence[tuple[Any, ...]],
    filters: Sequence[str] = (),
    grand_total_row: bool = True,
    grand_total_column: bool = True,
    subtotals: bool | Mapping[str, bool] = True,
    values_on_rows: bool = False,
    layout: str = "compact",
    classic: bool = False,
    repeat_item_labels: bool = False,
    subtotal_position: str | None = None,
    subtotal_function: str = "default",
    style: str = DEFAULT_STYLE,
    currency_symbol: str = "$",
    row_header_caption: str | None = None,
    column_header_caption: str | None = None,
    sort: Mapping[str, str] | None = None,
    sort_by_value: Mapping[str, str] | None = None,
    show_values_as: Mapping[Any, str] | None = None,
    group_dates: Mapping[str, Sequence[str]] | None = None,
    group_unused: bool = False,
    filter_values: Mapping[str, Any] | None = None,
    hide_items: Mapping[str, Any] | None = None,
) -> PivotSpec:
    """Check the request and return it as a ``PivotSpec``.

    Raises ``PivotValidationError`` for a request that is wrong, and
    ``UnsupportedPivotFeature`` for something valid in Excel that xlpivot does not write yet.
    """
    for label, group in (("rows", rows), ("columns", columns), ("filters", filters)):
        if isinstance(group, str):
            raise PivotValidationError(
                f"{label} must be a list of field names, not one string. Use [{group!r}]."
            )
        if not isinstance(group, (list, tuple)):
            raise PivotValidationError(
                f"{label} must be a list of field names, or left out. Found {group!r}."
            )
    for label, group in (("rows", rows), ("columns", columns), ("filters", filters)):
        for field_name in group:
            try:
                hash(field_name)
            except TypeError:
                raise PivotValidationError(
                    f"Each field in {label} must be a field name. Found {field_name!r}."
                ) from None
    check_currency_symbol(currency_symbol)
    grand_total_row = check_flag("grand_total_row", grand_total_row)
    grand_total_column = check_flag("grand_total_column", grand_total_column)
    values_on_rows = check_flag("values_on_rows", values_on_rows)
    classic = check_flag("classic", classic)
    repeat_item_labels = check_flag("repeat_item_labels", repeat_item_labels)
    if not isinstance(name, str):
        raise PivotValidationError(f"The pivot name must be text. Found {name!r}.")
    if not name or not name.strip():
        raise PivotValidationError("The pivot needs a name.")
    if any(ord(ch) < 32 for ch in name):
        raise PivotValidationError("The pivot name holds a control character. Remove it.")
    if len(name) > 255:
        raise PivotValidationError("The pivot name must be 255 characters or fewer.")
    if not rows and not columns:
        raise PivotValidationError("The pivot needs at least one row field.")
    items = _value_items(values)
    if not items:
        raise PivotValidationError("The pivot needs at least one value field.")
    style = _check_style(style)
    for label_, text in (
        ("row_header_caption", row_header_caption),
        ("column_header_caption", column_header_caption),
    ):
        if text is not None and (
            not isinstance(text, str)
            or not text.strip()
            or len(text) > 255
            or any(ord(ch) < 32 for ch in text)
        ):
            raise PivotValidationError(
                f"{label_} must be non-empty text of 255 characters or fewer, "
                "without control characters."
            )

    date_group: tuple[str, tuple[str, ...]] | None = None
    if group_dates is not None:
        rows, columns, date_group = _expand_group(
            group_dates, rows, columns, filters, layout, classic, sort, sort_by_value, group_unused
        )

    axis_fields = [*rows, *columns, *filters]
    repeated = sorted({f for f in axis_fields if axis_fields.count(f) > 1})
    if repeated:
        raise PivotValidationError(
            f"A field can sit on one axis only. Used more than once: {', '.join(repeated)}."
        )
    on_both = sorted(set(axis_fields) & {f for f, _, _ in items})
    if on_both:
        raise UnsupportedPivotFeature(
            f"a field used as a row, column or filter and also as a value ({', '.join(on_both)})",
            "Copy the column in the source and use the copy as the value.",
        )

    pairs: list[tuple[str, str]] = []
    formats: list[str | None] = []
    for field, how, fmt in items:
        key = how.lower() if isinstance(how, str) else how
        if key in _KNOWN_UNSUPPORTED_AGGREGATIONS:
            raise UnsupportedPivotFeature(
                f"the {how!r} aggregation", f"Use one of: {', '.join(SUPPORTED_AGGREGATIONS)}."
            )
        if key not in SUPPORTED_AGGREGATIONS:
            raise PivotValidationError(
                f"Unknown aggregation {how!r} for {field!r}. "
                f"Use one of: {', '.join(SUPPORTED_AGGREGATIONS)}."
            )
        pairs.append((field, key))
        formats.append(resolve_format(fmt, currency_symbol))
    if len(set(pairs)) != len(pairs):
        raise PivotValidationError("The same field and aggregation appear twice in values.")

    all_fields = [*rows, *columns]
    if isinstance(subtotals, Mapping):
        unknown = sorted(set(subtotals) - set(all_fields))
        if unknown:
            raise PivotValidationError(
                f"subtotals names {unknown[0]!r}, which is not a row or column field."
            )
        if any(not isinstance(v, bool) for v in subtotals.values()):
            raise PivotValidationError("subtotals values must be True or False.")
        off = {f for f in all_fields if not subtotals.get(f, True)}
    elif isinstance(subtotals, bool):
        off = set() if subtotals else set(all_fields)
    else:
        raise PivotValidationError("subtotals must be True, False or a dict of field names.")
    layout = _word("layout", layout, ("compact", "outline", "tabular"))
    subtotal_function = (
        subtotal_function.lower() if isinstance(subtotal_function, str) else subtotal_function
    )
    if subtotal_function != "default":
        if subtotal_function in ("sum", "count", "average", "min", "max"):
            raise UnsupportedPivotFeature(
                f"subtotal_function={subtotal_function!r}",
                "Subtotals follow the value's own aggregation. Use 'default'.",
            )
        raise PivotValidationError("subtotal_function must be 'default'.")
    subtotal_position_given = subtotal_position is not None
    if subtotal_position is None:
        subtotal_position = "bottom" if layout == "tabular" else "top"
    else:
        subtotal_position = _word("subtotal_position", subtotal_position, ("top", "bottom"))
    if classic:
        if layout == "compact":
            layout = "tabular"
        elif layout != "tabular":
            raise PivotValidationError("classic=True needs layout='tabular'.")
    if layout == "tabular" and subtotal_position == "top":
        explicit = subtotal_position_given
        if explicit:
            raise UnsupportedPivotFeature(
                "subtotals at the top in the tabular layout",
                "Excel shows tabular subtotals at the bottom. Use subtotal_position='bottom'.",
            )
    if repeat_item_labels and layout == "compact":
        raise PivotValidationError("repeat_item_labels needs layout='outline' or 'tabular'.")
    check_layout(rows, columns, len(pairs), filters, values_on_rows, layout, classic)
    sorts = _sorts(sort, sort_by_value, rows, columns, len(pairs))
    if date_group is not None and any(
        s[0] in {level_name(lv, date_group[0]) for lv in date_group[1]} for s in sorts
    ):
        raise UnsupportedPivotFeature("sorting a grouped date field")
    shows = _shows(show_values_as, pairs)
    if values_on_rows and layout != "compact" and (any(shows) or sorts):
        raise UnsupportedPivotFeature(
            "values_on_rows with the outline, tabular or classic layout together with "
            "show_values_as or sorting",
            "Use the compact layout for these.",
        )
    if any(shows) and any(by_value for _, _, by_value in sorts):
        raise UnsupportedPivotFeature(
            "sorting by value together with show_values_as",
            "Sort by name, or leave the values as they are.",
        )
    formats = [
        f if f is not None or s is None else "0.00%" for f, s in zip(formats, shows, strict=True)
    ]
    selected = clean_mapping("filter_values", filter_values)
    hidden = clean_mapping("hide_items", hide_items)
    for field_name, _ in selected:
        if field_name not in filters:
            raise PivotValidationError(
                f"filter_values names {field_name!r}, which is not in filters. Add it to "
                "filters, or use hide_items for a row or column field."
            )
    for field_name, _ in hidden:
        if field_name in filters:
            raise PivotValidationError(
                f"hide_items names {field_name!r}, a filter field. "
                "Choose its values with filter_values."
            )
        if field_name not in (*rows, *columns):
            raise PivotValidationError(
                f"hide_items names {field_name!r}, which is not a row or column field."
            )
        if date_group is not None and (
            field_name == date_group[0]
            or field_name in {level_name(lv, date_group[0]) for lv in date_group[1]}
        ):
            raise UnsupportedPivotFeature(
                "hiding items of a grouped date field",
                "Hide items of another field, or filter the dates in the source.",
            )
    if (selected or hidden) and any(by_value for _, _, by_value in sorts):
        raise UnsupportedPivotFeature(
            "sorting by value together with filter_values or hide_items",
            "Sort by name, or leave the filter values and hidden items out.",
        )

    return PivotSpec(
        name=name,
        rows=tuple(rows),
        columns=tuple(columns),
        values=tuple(pairs),
        formats=tuple(formats),
        shows=tuple(shows),
        filters=tuple(filters),
        grand_total_row=grand_total_row,
        grand_total_column=grand_total_column,
        no_subtotals=frozenset(off),
        values_on_rows=values_on_rows,
        layout=layout,
        classic=classic,
        repeat_labels=repeat_item_labels,
        subtotal_position=subtotal_position,
        style=style,
        row_header=row_header_caption or "Row Labels",
        column_header=column_header_caption or "Column Labels",
        sorts=sorts,
        group=date_group,
        selected=selected,
        hidden=hidden,
    )
