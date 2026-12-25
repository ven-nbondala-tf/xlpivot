"""Text of a date in an Excel number format, as Excel writes it in a subtotal row title."""

from __future__ import annotations

import datetime as dt
import re

from xlpivot.errors import UnsupportedPivotFeature

_MONTHS = (
    "January February March April May June July August September October November December"
).split()
_DAYS = "Monday Tuesday Wednesday Thursday Friday Saturday Sunday".split()

_TOKEN = re.compile(
    r'"(?P<quoted>[^"]*)"'
    r"|\\(?P<escaped>.)"
    r"|\[(?P<locale>\$-?[0-9A-Fa-f]*)\]"
    r"|\[(?P<elapsed>h+|m+|s+)\]"
    r"|(?P<date>yyyy|yy|mmmm|mmm|mm|m|dddd|ddd|dd|d|hh|h|ss|s|AM/PM|A/P)"
    r"|(?P<fraction>\.0+)"
    r"|(?P<literal>[-/:., +()$%]|\\?[0-9])",
    re.IGNORECASE,
)


def excel_serial(value: dt.datetime) -> float:
    delta = value - dt.datetime(1899, 12, 30)
    return delta.days + (delta.seconds + delta.microseconds / 1e6) / 86400


def format_date(value: dt.datetime, fmt: str) -> str:
    """``value`` as Excel shows it with the number format ``fmt``.

    Raises ``UnsupportedPivotFeature`` for a format this function has not been checked with.
    """
    if fmt.strip().lower() == "general":
        return f"{excel_serial(value):.15g}"
    section = re.split(r";(?=(?:[^\"]*\"[^\"]*\")*[^\"]*$)", fmt)[0]
    tokens = []
    pos = 0
    while pos < len(section):
        match = _TOKEN.match(section, pos)
        if match is None:
            raise UnsupportedPivotFeature(
                f"the date format {fmt!r} in the title of a subtotal row",
                "Use a source column format made of y, m, d, h, s, AM/PM and punctuation.",
            )
        tokens.append(match)
        pos = match.end()
    twelve = any((m.group("date") or "").upper() in ("AM/PM", "A/P") for m in tokens)
    kinds = [(m.group("date") or "").lower() for m in tokens]

    def is_minute(i: int) -> bool:
        before = next((k for k in reversed(kinds[:i]) if k), "")
        after = next((k for k in kinds[i + 1 :] if k), "")
        return before in ("h", "hh") or after in ("s", "ss")

    out: list[str] = []
    for i, m in enumerate(tokens):
        if m.group("quoted") is not None:
            out.append(m.group("quoted"))
        elif m.group("escaped") is not None:
            out.append(m.group("escaped"))
        elif m.group("locale") is not None:
            continue
        elif m.group("elapsed") is not None:
            raise UnsupportedPivotFeature(
                f"the elapsed time format {fmt!r} in the title of a subtotal row"
            )
        elif m.group("fraction") is not None:
            digits = len(m.group("fraction")) - 1
            out.append(f".{value.microsecond:06d}"[: digits + 1])
        elif m.group("literal") is not None:
            out.append(m.group("literal").lstrip("\\"))
        else:
            code = m.group("date")
            low = code.lower()
            if low == "yyyy":
                out.append(f"{value.year:04d}")
            elif low == "yy":
                out.append(f"{value.year % 100:02d}")
            elif low in ("m", "mm") and is_minute(i):
                out.append(f"{value.minute:02d}" if low == "mm" else str(value.minute))
            elif low == "mmmm":
                out.append(_MONTHS[value.month - 1])
            elif low == "mmm":
                out.append(_MONTHS[value.month - 1][:3])
            elif low == "mm":
                out.append(f"{value.month:02d}")
            elif low == "m":
                out.append(str(value.month))
            elif low == "dddd":
                out.append(_DAYS[value.weekday()])
            elif low == "ddd":
                out.append(_DAYS[value.weekday()][:3])
            elif low == "dd":
                out.append(f"{value.day:02d}")
            elif low == "d":
                out.append(str(value.day))
            elif low in ("h", "hh"):
                hour = (value.hour % 12 or 12) if twelve else value.hour
                out.append(f"{hour:02d}" if low == "hh" else str(hour))
            elif low in ("s", "ss"):
                out.append(f"{value.second:02d}" if low == "ss" else str(value.second))
            elif low == "am/pm":
                text = "AM" if value.hour < 12 else "PM"
                out.append(text if code.isupper() else text.lower())
            else:  # a/p
                text = "A" if value.hour < 12 else "P"
                out.append(text if code.isupper() else text.lower())
    return "".join(out)
