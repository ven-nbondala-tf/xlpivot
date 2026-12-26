"""The pivot cache definition and records parts."""

from __future__ import annotations

import datetime as dt
from collections.abc import Iterable
from typing import Any

from xlpivot.compute import distinct
from xlpivot.source import Source
from xlpivot.xml import (
    CACHE_EXT,
    CREATED_VERSION,
    HEADER,
    MAIN_NS,
    MIN_REFRESHABLE_VERSION,
    REFRESHED_VERSION,
    REL_NS,
    date_text,
    esc,
    item,
    num,
)


def shared_attrs(column: list[Any], kinds: frozenset[str]) -> list[tuple[str, str]]:
    """The ``contains...`` attributes Excel writes on ``sharedItems`` for one column."""
    has_s, has_n, has_d, has_b = (k in kinds for k in ("s", "n", "d", "b"))
    attrs: list[tuple[str, str]] = []
    if "l" in kinds:
        # Excel writes no other attribute for a true/false column, only containsBlank.
        return [("containsBlank", "1")] if has_b else attrs
    if has_s and has_n:
        attrs.append(("containsMixedTypes", "1"))
    if not (has_s or has_b):
        attrs.append(("containsSemiMixedTypes", "0"))
    if has_d or kinds == {"b"}:
        attrs.append(("containsNonDate", "0"))
    if has_d:
        attrs.append(("containsDate", "1"))
    if not has_s:
        attrs.append(("containsString", "0"))
    if has_b:
        attrs.append(("containsBlank", "1"))
    if has_n:
        numbers = [v for v in column if v is not None and not isinstance(v, (str, dt.datetime))]
        attrs.append(("containsNumber", "1"))
        if all(isinstance(v, int) or float(v).is_integer() for v in numbers):
            attrs.append(("containsInteger", "1"))
        attrs.append(("minValue", num(min(numbers))))
        attrs.append(("maxValue", num(max(numbers))))
    if has_d:
        dates = [v for v in column if isinstance(v, dt.datetime)]
        attrs.append(("minDate", date_text(min(dates))))
        # Excel writes the day after the last date, as the end of the range.
        last = max(dates).replace(hour=0, minute=0, second=0, microsecond=0)
        attrs.append(("maxDate", date_text(last + dt.timedelta(days=1))))
    return attrs


def definition_xml(source: Source, axis_fields: Iterable[str], refresh_on_open: bool) -> bytes:
    """``pivotCacheDefinitionN.xml``. Fields on an axis get shared items, the rest are inline."""
    on_axis = set(axis_fields)
    if source.table:
        where = f'<worksheetSource name="{esc(source.table)}"/>'
    else:
        where = f'<worksheetSource ref="{source.ref}" sheet="{esc(source.sheet)}"/>'
    fields = []
    n_real = source.real_count
    group = source.group
    for i, (name, column, kinds) in enumerate(
        zip(source.headers[:n_real], source.columns[:n_real], source.kinds[:n_real], strict=True)
    ):
        attrs = shared_attrs(column, kinds)
        body = ""
        if name in on_axis:
            shared = distinct(column)
            attrs.append(("count", str(len(shared))))
            body = "".join(item(v) for v in shared)
        text = "".join(f' {k}="{v}"' for k, v in attrs)
        inner = f"<sharedItems{text}>{body}</sharedItems>" if body else f"<sharedItems{text}/>"
        fmt = str(source.numfmt_ids[i] if source.numfmt_ids else 14) if "d" in kinds else "0"
        tail = (
            f'<fieldGroup par="{len(source.headers) - 1}"/>'
            if group and name == group.field
            else ""
        )
        fields.append(f'<cacheField name="{esc(name)}" numFmtId="{fmt}">{inner}{tail}</cacheField>')
    if group is not None:
        base = source.index(group.field)
        for level, name in zip(group.levels, group.names(), strict=True):
            entries = "".join(f'<s v="{esc(v).replace("&gt;", ">")}"/>' for v in group.items(level))
            fields.append(
                f'<cacheField name="{esc(name)}" numFmtId="0" databaseField="0">'
                f'<fieldGroup base="{base}"><rangePr groupBy="{level}"'
                f' startDate="{date_text(group.start)}" endDate="{date_text(group.end)}"/>'
                f'<groupItems count="{len(group.items(level))}">{entries}</groupItems>'
                "</fieldGroup></cacheField>"
            )
    refresh = ' refreshOnLoad="1"' if refresh_on_open else ""
    xml = (
        f'{HEADER}<pivotCacheDefinition xmlns="{MAIN_NS}" xmlns:r="{REL_NS}" r:id="rId1"'
        f' createdVersion="{CREATED_VERSION}" refreshedVersion="{REFRESHED_VERSION}"'
        f' minRefreshableVersion="{MIN_REFRESHABLE_VERSION}" recordCount="{source.n_records}"'
        f"{refresh}>"
        f'<cacheSource type="worksheet">{where}</cacheSource>'
        f'<cacheFields count="{len(fields)}">{"".join(fields)}</cacheFields>'
        f"{CACHE_EXT}</pivotCacheDefinition>"
    )
    return xml.encode("utf-8")


def records_xml(source: Source, axis_fields: Iterable[str]) -> bytes:
    """``pivotCacheRecordsN.xml``. Axis fields point at shared items, the rest hold values."""
    on_axis = set(axis_fields)
    index: list[dict[Any, int] | None] = []
    n_real = source.real_count
    columns = source.columns[:n_real]
    for name, column in zip(source.headers[:n_real], columns, strict=True):
        index.append({v: i for i, v in enumerate(distinct(column))} if name in on_axis else None)
    rows = []
    for r in range(source.n_records):
        parts = []
        for col, lookup in zip(columns, index, strict=True):
            v = col[r]
            parts.append(f'<x v="{lookup[v]}"/>' if lookup is not None else item(v))
        rows.append(f"<r>{''.join(parts)}</r>")
    xml = (
        f'{HEADER}<pivotCacheRecords xmlns="{MAIN_NS}" xmlns:r="{REL_NS}"'
        f' count="{source.n_records}">{"".join(rows)}</pivotCacheRecords>'
    )
    return xml.encode("utf-8")
