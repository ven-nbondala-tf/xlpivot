"""Column widths that fit what a pivot (or a data sheet) shows.

Excel keeps every column at 8.43 characters unless something sets another width, so a pivot of
currency values shows ``########`` and long labels are cut. This module renders the text Excel
would show in each cell, measures it in the units of a column width (the width of the digit 0 in
the default font), and widens the columns that need it. It only widens: a column that is already
wider keeps its width, because it may hold other content.

Excel's own "Autofit column widths on update" (``useAutoFormatting``) refits the columns when the
pivot is refreshed, in both directions. xlpivot writes that flag, so after a refresh in Excel the
widths are Excel's own. These widths are the ones the file opens with.
"""

from __future__ import annotations

import datetime as dt
import decimal
import math
import re
from collections.abc import Iterable, Sequence
from typing import Any

from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.worksheet.dimensions import ColumnDimension

MIN_WIDTH = 8.0
MAX_WIDTH = 60.0
DEFAULT_WIDTH = 8.43
PADDING = 0.7  # cell margins and the filter button, in column width units
BOLD_FACTOR = 1.07
INDENT = 1.0  # per level of the compact layout
BUTTON = 1.6  # the expand and collapse button in front of an item that has children
DROPDOWN = 2.0  # the filter button in a heading cell such as Row Labels

# Width of each character relative to the digit 0 (Calibri). Anything else counts as one digit.
_NARROW = dict.fromkeys("il.,:;'|!", 0.47)
_WIDTHS: dict[str, float] = {
    " ": 0.45, "-": 0.6, "(": 0.6, ")": 0.6, "%": 1.41, "/": 0.8, "_": 1.0, "+": 1.0,
    "#": 1.0, "$": 1.0, "&": 1.2, "@": 1.8, "*": 0.7, "\"": 0.6, "[": 0.6, "]": 0.6,
    "A": 1.14, "B": 1.07, "C": 1.05, "D": 1.21, "E": 0.96, "F": 0.91, "G": 1.24, "H": 1.23,
    "I": 0.5, "J": 0.63, "K": 1.03, "L": 0.83, "M": 1.69, "N": 1.27, "O": 1.31, "P": 1.02,
    "Q": 1.33, "R": 1.07, "S": 0.91, "T": 0.96, "U": 1.27, "V": 1.12, "W": 1.76, "X": 1.02,
    "Y": 0.96, "Z": 0.92,
    "a": 0.95, "b": 1.04, "c": 0.83, "d": 1.04, "e": 0.98, "f": 0.6, "g": 0.93, "h": 1.04,
    "k": 0.9, "m": 1.58, "n": 1.04, "o": 1.04, "p": 1.04, "q": 1.04, "r": 0.69, "s": 0.77,
    "t": 0.66, "u": 1.04, "v": 0.89, "w": 1.41, "x": 0.85, "y": 0.89, "z": 0.78,
}  # fmt: skip
_WIDTHS.update(_NARROW)


def text_width(text: str, bold: bool = False) -> float:
    """The width of ``text`` in column width units, for one line in the default font."""
    total = 0.0
    for ch in text:
        if ch in _WIDTHS:
            total += _WIDTHS[ch]
        elif ord(ch) > 0x2E7F:
            total += 2.0  # East Asian characters are about two digits wide
        else:
            total += 1.0
    return total * BOLD_FACTOR if bold else total


# ------------------------------------------------------------------ display text


def _round_half_up(value: float, places: int) -> decimal.Decimal:
    d = decimal.Decimal(repr(value)) if isinstance(value, float) else decimal.Decimal(value)
    return d.quantize(decimal.Decimal(1).scaleb(-places), rounding=decimal.ROUND_HALF_UP)


def _general(value: Any) -> str:
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, int):
        return str(value)
    if isinstance(value, float):
        if math.isnan(value) or math.isinf(value):
            return "#NUM!"
        text = f"{value:.10g}"
        if "e" in text:
            text = f"{value:.5E}".replace("E+0", "E+").replace("E-0", "E-")
        return text
    if isinstance(value, decimal.Decimal):
        return _general(float(value))
    return str(value)


_DATE_CHARS = re.compile(r"(?<![\\])[ymdhs]", re.I)


def _sections(fmt: str) -> list[str]:
    parts, current, quoted, escaped, bracket = [], "", False, False, False
    for ch in fmt:
        if escaped:
            current += ch
            escaped = False
        elif ch == "\\":
            current += ch
            escaped = True
        elif ch == '"':
            quoted = not quoted
            current += ch
        elif ch == "[" and not quoted:
            bracket = True
            current += ch
        elif ch == "]" and not quoted:
            bracket = False
            current += ch
        elif ch == ";" and not quoted and not bracket:
            parts.append(current)
            current = ""
        else:
            current += ch
    parts.append(current)
    return parts


def _tokens(section: str) -> list[tuple[str, str]]:
    """Literal and placeholder pieces: ("lit", text), ("num", chars), ("pct", "%")."""
    out: list[tuple[str, str]] = []
    i = 0
    while i < len(section):
        ch = section[i]
        if ch == '"':
            j = section.find('"', i + 1)
            j = len(section) if j < 0 else j
            out.append(("lit", section[i + 1 : j]))
            i = j + 1
        elif ch == "\\" and i + 1 < len(section):
            out.append(("lit", section[i + 1]))
            i += 2
        elif ch == "_" and i + 1 < len(section):
            out.append(("lit", section[i + 1]))  # a space as wide as that character
            i += 2
        elif ch == "*" and i + 1 < len(section):
            i += 2  # fill character: no width of its own
        elif ch == "[":
            j = section.find("]", i)
            j = len(section) - 1 if j < 0 else j
            inner = section[i + 1 : j]
            if inner.startswith("$"):
                out.append(("lit", inner[1:].split("-")[0]))  # [$€-407] shows the symbol
            i = j + 1
        elif ch in "0#?.,":
            j = i
            while j < len(section) and section[j] in "0#?.,":
                j += 1
            out.append(("num", section[i:j]))
            i = j
        elif ch in "Ee" and section[i + 1 : i + 2] in ("+", "-"):
            out.append(("exp", section[i : i + 2]))
            i += 2
        elif ch == "%":
            out.append(("pct", "%"))
            i += 1
        else:
            out.append(("lit", ch))
            i += 1
    return out


def _number_text(value: float, fmt: str) -> str:
    sections = _sections(fmt)
    negative = value < 0
    if negative and len(sections) >= 2:
        section, sign = sections[1], ""
    elif value == 0 and len(sections) >= 3:
        section, sign = sections[2], ""
    else:
        section, sign = sections[0], "-" if negative else ""
    tokens = _tokens(section)
    scale = 100 ** sum(1 for kind, _ in tokens if kind == "pct")
    pattern = next((t for kind, t in tokens if kind == "num" and any(c in t for c in "0#?")), "")
    magnitude = abs(value) * scale
    if "," in pattern.rstrip(",") or pattern.endswith(","):
        trailing = len(pattern) - len(pattern.rstrip(","))
        magnitude /= 1000**trailing
        pattern = pattern.rstrip(",")
    grouped = "," in pattern
    decimals = len(pattern.split(".")[1].replace(",", "")) if "." in pattern else 0
    whole = pattern.split(".")[0].replace(",", "")
    min_digits = whole.count("0")
    rounded = _round_half_up(magnitude, decimals)
    digits = f"{rounded:,.{decimals}f}" if grouped else f"{rounded:.{decimals}f}"
    head, _, tail = digits.partition(".")
    if min_digits == 0 and head == "0" and (decimals or not whole):
        head = ""
    head = head.rjust(min_digits + (head.count(",")), "0") if min_digits else head
    body = head + ("." + tail if decimals else "")
    out, placed = "", False
    for kind, text in tokens:
        if kind == "num" and any(c in text for c in "0#?") and not placed:
            out += body
            placed = True
        elif kind == "num":
            continue
        elif kind == "pct":
            out += "%"
        elif kind == "exp":
            out += "E+00"
        else:
            out += text
    if not placed:
        out += body
    return sign + out


_MONTHS = [dt.date(2000, m, 1).strftime("%B") for m in range(1, 13)]


def _date_text(value: dt.date | dt.datetime, fmt: str) -> str:
    section = _sections(fmt)[0]
    tokens: list[str] = []
    i = 0
    while i < len(section):
        ch = section[i]
        if ch == '"':
            j = section.find('"', i + 1)
            j = len(section) if j < 0 else j
            tokens.append(section[i + 1 : j])
            i = j + 1
        elif ch == "\\" and i + 1 < len(section):
            tokens.append(section[i + 1])
            i += 2
        elif ch == "[":
            j = section.find("]", i)
            i = (len(section) if j < 0 else j) + 1
        elif ch in "_*" and i + 1 < len(section):
            i += 2
        elif ch.lower() in "ymdhs":
            j = i
            while j < len(section) and section[j].lower() == ch.lower():
                j += 1
            tokens.append(section[i:j])
            i = j
        elif section[i : i + 5].upper() == "AM/PM" or section[i : i + 3].upper() == "A/P":
            tokens.append("AM")
            i += 5 if section[i : i + 5].upper() == "AM/PM" else 3
        else:
            tokens.append(ch)
            i += 1
    stamp = (
        value if isinstance(value, dt.datetime) else dt.datetime(value.year, value.month, value.day)
    )
    twelve = any(t.upper() in ("AM",) for t in tokens)
    out = ""
    for n, t in enumerate(tokens):
        low = t.lower()
        if low and low[0] == "y" and set(low) == {"y"}:
            out += f"{stamp.year:04d}" if len(t) > 2 else f"{stamp.year % 100:02d}"
        elif low and low[0] == "m" and set(low) == {"m"}:
            before = "".join(tokens[:n]).lower()
            after = "".join(tokens[n + 1 :]).lower()
            if len(t) <= 2 and (
                before.rstrip(":. ").endswith("h") or after.lstrip(":. ").startswith("s")
            ):
                out += f"{stamp.minute:02d}" if len(t) == 2 else str(stamp.minute)
            elif len(t) == 1:
                out += str(stamp.month)
            elif len(t) == 2:
                out += f"{stamp.month:02d}"
            elif len(t) == 3:
                out += _MONTHS[stamp.month - 1][:3]
            elif len(t) == 4:
                out += _MONTHS[stamp.month - 1]
            else:
                out += _MONTHS[stamp.month - 1][:1]
        elif low and low[0] == "d" and set(low) == {"d"}:
            if len(t) == 1:
                out += str(stamp.day)
            elif len(t) == 2:
                out += f"{stamp.day:02d}"
            elif len(t) == 3:
                out += stamp.strftime("%a")
            else:
                out += stamp.strftime("%A")
        elif low and low[0] == "h" and set(low) == {"h"}:
            hour = (stamp.hour % 12 or 12) if twelve else stamp.hour
            out += f"{hour:02d}" if len(t) == 2 else str(hour)
        elif low and low[0] == "s" and set(low) == {"s"}:
            out += f"{stamp.second:02d}" if len(t) == 2 else str(stamp.second)
        elif t == "AM":
            out += "AM"
        else:
            out += t
    return out


def display_text(value: Any, fmt: str | None = None) -> str:
    """The text Excel shows for a cell with this value and number format."""
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, str):
        return value
    fmt = fmt or "General"
    if isinstance(value, dt.datetime | dt.date):
        if fmt == "General":
            fmt = "yyyy-mm-dd" if not isinstance(value, dt.datetime) else "yyyy-mm-dd hh:mm:ss"
        return _date_text(value, fmt)
    if isinstance(value, int | float | decimal.Decimal):
        if fmt == "General" or fmt == "@":
            return _general(value)
        if _DATE_CHARS.search(re.sub(r'"[^"]*"|\[[^\]]*\]|\\.', "", fmt)):
            return _general(value)  # a number shown with a date format: rare, keep General
        return _number_text(float(value), fmt)
    return str(value)


# ------------------------------------------------------------------ widths


def _bounded(width: float) -> float:
    return min(MAX_WIDTH, max(MIN_WIDTH, width))


def widest_text(cells: Iterable[tuple[str, bool, float]]) -> float:
    """The width a column needs for (text, bold, extra width) items."""
    needed = 0.0
    for text, bold, extra in cells:
        needed = max(needed, text_width(text, bold) + extra)
    return _bounded(needed + PADDING)


def _span(dim: ColumnDimension) -> tuple[int, int]:
    low = dim.min or column_index_from_string(dim.index)
    return low, dim.max or low


def _covering(ws: Any, index: int) -> ColumnDimension | None:
    for dim in ws.column_dimensions.values():
        low, high = _span(dim)
        if low <= index <= high:
            return dim
    return None


def current_width(ws: Any, index: int) -> float:
    """The width a column has now, from its own setting or the sheet's default."""
    dim = _covering(ws, index)
    if dim is not None and dim.width and not dim.hidden:
        return float(dim.width)
    default = getattr(ws.sheet_format, "defaultColWidth", None)
    return float(default) if default else DEFAULT_WIDTH


def widen(ws: Any, widths: dict[int, float]) -> None:
    """Widen each column to its width. A column that is wider already keeps its width."""
    for index, wanted in sorted(widths.items()):
        if wanted <= current_width(ws, index) + 1e-9:
            continue
        letter = get_column_letter(index)
        dim = _covering(ws, index)
        if dim is not None and _span(dim)[0] != _span(dim)[1]:
            _split(ws, dim)
        dim = ws.column_dimensions[letter]
        dim.width = round(wanted, 2)
        dim.bestFit = True


def _split(ws: Any, dim: ColumnDimension) -> None:
    """Replace a column dimension that spans several columns by one per column."""
    low, high = _span(dim)
    old = {k: getattr(dim, k) for k in ("width", "hidden", "bestFit", "outlineLevel", "collapsed")}
    for key in [k for k, v in ws.column_dimensions.items() if v is dim]:
        del ws.column_dimensions[key]
    for index in range(low, high + 1):
        letter = get_column_letter(index)
        copy = ws.column_dimensions[letter]
        for k, v in old.items():
            setattr(copy, k, v)
        copy.min = copy.max = index


def fit_pivot(ws: Any, spec: Any, laid: Any, origin: tuple[int, int, int]) -> dict[int, float]:
    """The width each column of a freshly written pivot needs, by sheet column index."""
    top, row0, col0 = origin
    wanted: dict[int, float] = {}
    n_labels = laid.n_label_cols
    indented = spec.layout == "compact"
    for i, line in enumerate(laid.grid):
        entry = (
            laid.rows[i - laid.first_data_row]
            if i >= laid.first_data_row and (i - laid.first_data_row < len(laid.rows))
            else None
        )
        row_bold = i < laid.first_data_row or (
            entry is not None and entry.kind in ("subtotal", "grand", "item")
        )
        for j, value in enumerate(line):
            if value is None:
                continue
            cell = ws.cell(row0 + i, col0 + j)
            text = display_text(value, cell.number_format)
            bold = row_bold
            if j >= n_labels and j - n_labels < len(laid.cols):
                bold = bold or laid.cols[j - n_labels][2] in ("grand", "sub")
            extra = DROPDOWN if i < laid.first_data_row and isinstance(value, str) else 0.0
            if j < n_labels and entry is not None:
                if indented:
                    extra += INDENT * max(len(entry.key) - 1, 0)
                if entry.kind == "item" and spec.layout in ("compact", "outline"):
                    extra += BUTTON
            width = text_width(text, bold) + extra
            col = col0 + j
            wanted[col] = max(wanted.get(col, 0.0), width)
    for line in laid.page:
        for j, value in enumerate(line):
            if value is None:
                continue
            col = col0 + j
            wanted[col] = max(wanted.get(col, 0.0), text_width(display_text(value)))
    return {col: _bounded(w + PADDING) for col, w in wanted.items()}


def fit_data_columns(
    heads: Sequence[str], table: Sequence[Sequence[Any]], formats: dict[int, str] | None = None
) -> list[float]:
    """Widths for a data sheet: the header and the widest values of each column."""
    formats = formats or {}
    out: list[float] = []
    for j, head in enumerate(heads):
        fmt = formats.get(j)
        column = [row[j] for row in table if j < len(row) and row[j] is not None]
        candidates = _widest_candidates(column)
        needed = text_width(str(head), True) + 2.0  # room for the filter button
        for value in candidates:
            needed = max(needed, text_width(display_text(value, fmt)))
        out.append(_bounded(needed + PADDING))
    return out


def _widest_candidates(column: list[Any]) -> list[Any]:
    """The few values that can be the widest, so a million rows are not all measured."""
    if len(column) <= 2000:
        return column
    texts = [v for v in column if isinstance(v, str)]
    picked: list[Any] = sorted(texts, key=len, reverse=True)[:20]
    numbers = [
        v
        for v in column
        if isinstance(v, int | float | decimal.Decimal) and not isinstance(v, bool)
    ]
    if numbers:
        picked += [min(numbers), max(numbers)]
        picked += sorted(numbers, key=lambda v: len(_general(v)), reverse=True)[:10]
    others = [
        v
        for v in column
        if not isinstance(v, str | int | float | decimal.Decimal) or isinstance(v, bool)
    ]
    return picked + others[:50] + [v for v in column if isinstance(v, dt.datetime)][:5]


# ------------------------------------------------------------------ the public function

TITLE_SIZE = 14.0  # a cell in a font this large is a title: it overflows into its neighbours


def _cells_of(ws: Any, cells: str | None) -> Any:
    if cells is None:
        return ws.iter_rows()
    try:
        return ws[cells]
    except (ValueError, TypeError, KeyError):
        from xlpivot.errors import PivotValidationError

        raise PivotValidationError(
            f"cells must be a range such as 'A1:D20' or a column such as 'B:B'. Found {cells!r}."
        ) from None


def autofit(ws: Any, cells: str | None = None) -> dict[str, float]:
    """Widen the columns of a worksheet (or of one range) to what their cells show.

    The same rules as the pivot columns: the text is what Excel shows for the value with the
    cell's number format, bold text is a little wider, the indent of a cell counts, the width is
    at least 8 and at most 60, and a column that is already wider keeps its width.

    Parameters
    ----------
    ws : openpyxl worksheet
        Any sheet, with or without pivots.
    cells : str, optional
        A range such as ``"A1:D20"`` or a column such as ``"B:B"``. The default is every cell.

    Returns
    -------
    dict
        The columns that were widened, by letter, with the width each one now has.

    Notes
    -----
    Cells that do not set the width of their column are left out: formulas (their value is not
    known without Excel), merged cells, cells that wrap their text, and titles (a font of 14 pt
    or more, which overflows into the empty cells beside it). Hidden columns are left alone.
    """
    wanted: dict[int, float] = {}
    for row in _cells_of(ws, cells):
        for cell in row if isinstance(row, tuple) else (row,):
            value = cell.value
            if value is None or getattr(cell, "column", None) is None:
                continue
            if isinstance(value, str) and value.startswith("=") and cell.data_type == "f":
                continue
            if cell.coordinate in ws.merged_cells:
                continue
            font, alignment = cell.font, cell.alignment
            if alignment is not None and alignment.wrap_text:
                continue
            if font is not None and font.sz is not None and float(font.sz) >= TITLE_SIZE:
                continue
            bold = bool(font is not None and font.b)
            indent = float(alignment.indent or 0) * INDENT if alignment is not None else 0.0
            width = text_width(display_text(value, cell.number_format), bold) + indent
            wanted[cell.column] = max(wanted.get(cell.column, 0.0), width)
    hidden = {
        i for i in wanted if (dim := _covering(ws, i)) is not None and getattr(dim, "hidden", False)
    }
    sized = {i: _bounded(w + PADDING) for i, w in wanted.items() if i not in hidden}
    before = {i: current_width(ws, i) for i in sized}
    widen(ws, sized)
    return {
        get_column_letter(i): round(current_width(ws, i), 2)
        for i in sorted(sized)
        if current_width(ws, i) > before[i] + 1e-9
    }
