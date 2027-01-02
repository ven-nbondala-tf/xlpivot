"""Write the refreshed parts of a pivot into a copy of the original zip, and nothing else.

``refresh`` builds the new pivot table, cache definition, cache records and cells in memory.
This module puts them into the file: the three pivot parts replace the original parts under the
original names, the cells of the pivot replace the cells in its sheet part, and every other part
of the zip is copied byte for byte. See docs/DECISIONS.md.
"""

from __future__ import annotations

import datetime as dt
import math
import re
import zipfile
from dataclasses import dataclass
from typing import Any
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape

from openpyxl.styles.numbers import BUILTIN_FORMATS
from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.utils.datetime import to_excel

from xlpivot.check import _M, _targets
from xlpivot.errors import RefreshRefused

_ERRORS = {"#DIV/0!", "#N/A", "#NAME?", "#NULL!", "#NUM!", "#REF!", "#VALUE!"}


@dataclass(frozen=True)
class PivotParts:
    """Where one pivot lives in a package."""

    sheet: str
    sheet_part: str
    table: str
    cache: str
    records: str
    cache_id: str
    records_rid: str


def package_map(
    z: Any, sheets: list[tuple[str, str]], pivot_parts: list[tuple[str, str]]
) -> dict[tuple[str, str], PivotParts]:
    """(sheet name, pivot name) -> the parts of that pivot, for an open archive."""
    part_of = dict(sheets)
    found: dict[tuple[str, str], PivotParts] = {}
    for sheet, table in pivot_parts:
        root = ET.fromstring(z.read(table))
        cache = next(
            (t for _, (k, t) in _targets(z, table).items() if k.endswith("CacheDefinition")), None
        )
        if cache is None:
            continue
        records = next(
            ((rid, t) for rid, (k, t) in _targets(z, cache).items() if k.endswith("CacheRecords")),
            None,
        )
        if records is None:
            continue
        found[(sheet, root.get("name", ""))] = PivotParts(
            sheet, part_of[sheet], table, cache, records[1], root.get("cacheId", ""), records[0]
        )
    return found


def carry_ids(table_xml: bytes, cache_xml: bytes, old: PivotParts) -> tuple[bytes, bytes]:
    """Give the new parts the identifiers that the untouched parts of the file refer to."""
    table = re.sub(
        rb'(<pivotTableDefinition\b[^>]*?\scacheId=")\d+(")',
        rb"\g<1>%b\2" % old.cache_id.encode(),
        table_xml,
        count=1,
    )
    cache = re.sub(
        rb'(<pivotCacheDefinition\b[^>]*?\sr:id=")[^"]*(")',
        rb"\g<1>%b\2" % old.records_rid.encode(),
        cache_xml,
        count=1,
    )
    if table == table_xml and f'cacheId="{old.cache_id}"'.encode() not in table_xml:
        raise RefreshRefused("The pivot table definition has no cache id to carry over.")
    return table, cache


def format_codes(styles_xml: bytes | None) -> dict[int, str]:
    """Custom number format id -> format code, from styles.xml."""
    if styles_xml is None:
        return {}
    root = ET.fromstring(styles_xml)
    return {int(n.get("numFmtId", "0")): n.get("formatCode", "") for n in root.iter(_M + "numFmt")}


def renumber_formats(xml: bytes, new_codes: dict[int, str], old_codes: dict[int, str]) -> bytes:
    """Give the number formats in a pivot part the ids the original styles.xml uses.

    The parts are made in a workbook whose styles.xml numbers the custom formats in its own
    order. The original styles.xml stays as it is, so the ids are translated by format code.
    """
    by_code = {code: i for i, code in sorted(old_codes.items(), reverse=True)}

    def swap(m: re.Match[bytes]) -> bytes:
        ident = int(m.group(2))
        if ident < 164:  # built in formats have the same id everywhere
            return m.group(0)
        code = new_codes.get(ident)
        if code is None or code not in by_code:
            raise RefreshRefused(
                f"The file has no number format {code!r}, which the refreshed pivot needs. "
                "Refresh the pivot in Excel. Nothing was changed."
            )
        return m.group(1) + str(by_code[code]).encode() + m.group(3)

    return re.sub(rb'(\snumFmtId=")(\d+)(")', swap, xml)


# ---------------------------------------------------------------- the cache's link to slicers


def extension_id(cache_xml: bytes) -> str | None:
    """The id that slicers and timelines use for this cache (x14:pivotCacheDefinition), or None."""
    for node in ET.fromstring(cache_xml).iter():
        if node.tag.rsplit("}", 1)[-1] == "pivotCacheDefinition" and node.get("pivotCacheId"):
            return node.get("pivotCacheId")
    return None


_EMPTY_CACHE_EXT = re.compile(
    rb'<ext\b[^>]*uri="\{725AE2AE-9491-48be-B2B4-4EB974FC3084\}"[^>]*>'
    rb"<x14:pivotCacheDefinition\s*/></ext>"
)


def carry_cache_extension(old_cache: bytes, new_cache: bytes) -> bytes:
    """Put the extension list of the old cache definition into the new one.

    Excel keeps the id that slicers use for the cache there. Without it the slicers would no
    longer be connected to the cache, although their own parts are unchanged. The new definition
    has an empty extension of the same kind, which is replaced: two with one URI are an error.
    """
    start = old_cache.find(b"<extLst>")
    end = old_cache.find(b"</extLst>", start)
    if start < 0 or end < 0:
        return new_cache
    inner = old_cache[start + len(b"<extLst>") : end]
    new_cache = _EMPTY_CACHE_EXT.sub(b"", new_cache)
    if b"<extLst></extLst>" in new_cache:
        new_cache = new_cache.replace(b"<extLst></extLst>", b"")
    if b"<extLst>" in new_cache:
        at = new_cache.rindex(b"</extLst>")
        return new_cache[:at] + inner + new_cache[at:]
    at = new_cache.rindex(b"</pivotCacheDefinition>")
    return new_cache[:at] + b"<extLst>" + inner + b"</extLst>" + new_cache[at:]


# ---------------------------------------------------------------- pivot charts


def chart_formats(table_xml: bytes) -> bytes | None:
    """The chartFormats element of a pivot table definition, as it is written, or None."""
    start = table_xml.find(b"<chartFormats")
    if start < 0:
        return None
    end = table_xml.find(b"</chartFormats>", start)
    return None if end < 0 else table_xml[start : end + len(b"</chartFormats>")]


def _items_by_field(table_xml: bytes) -> list[list[tuple[str, str]]]:
    """The items of every pivot field of a table definition, as (index, "default" or "")."""
    fields = ET.fromstring(table_xml).find(_M + "pivotFields")
    out: list[list[tuple[str, str]]] = []
    for field in fields if fields is not None else []:
        items = field.find(_M + "items")
        out.append(
            []
            if items is None
            else [(i.get("x", ""), "default" if i.get("t") == "default" else "") for i in items]
        )
    return out


def _field_names(cache_xml: bytes) -> list[str]:
    return [f.get("name", "") for f in ET.fromstring(cache_xml).iter(_M + "cacheField")]


def carry_chart_formats(
    old_table: bytes, new_table: bytes, old_cache: bytes, new_cache: bytes
) -> bytes | None:
    """The new table definition with the old chart formats, or None if they no longer fit.

    A chart format names a field and the items of it that a series is drawn from, by position. It
    fits when the fields are the same and every field it names has the same items as before.
    """
    formats = chart_formats(old_table)
    if formats is None:
        return new_table
    names = _field_names(old_cache)
    if names != _field_names(new_cache):
        return None
    named: set[int] = set()
    for node in ET.fromstring(formats).iter():
        if node.tag.rsplit("}", 1)[-1] != "reference" or not len(node):
            continue
        if node.get("field") == "4294967294":  # the values
            continue
        index = int(node.get("field", "-1"))
        if not 0 <= index < len(names):
            return None  # a reference to a field the cache does not have
        named.add(index)
    if named:
        old_items, new_items = _items_by_field(old_table), _items_by_field(new_table)
        old_shared, new_shared = shared_items(old_cache), shared_items(new_cache)
        for index in named:
            same = index < len(old_items) and index < len(new_items)
            if not same or old_items[index] != new_items[index]:
                return None
            if old_shared.get(names[index]) != new_shared.get(names[index]):
                return None
    marker = new_table.find(b"<pivotTableStyleInfo")
    if marker < 0:
        marker = new_table.rindex(b"</pivotTableDefinition>")
    return new_table[:marker] + formats + new_table[marker:]


# ---------------------------------------------------------------- slicers


def shared_items(cache_xml: bytes) -> dict[str, list[tuple[str, str]]]:
    """Field name -> its shared items as (kind, value), in order. Fields with none are left out."""
    root = ET.fromstring(cache_xml)
    out: dict[str, list[tuple[str, str]]] = {}
    for field in root.iter(_M + "cacheField"):
        items = field.find(_M + "sharedItems")
        if items is not None and len(items):
            out[field.get("name", "")] = [
                (child.tag.rsplit("}", 1)[-1], child.get("v", "")) for child in items
            ]
    return out


def slicer_fields(z: Any) -> dict[str, set[str]]:
    """Cache id -> the names of the fields that slicers and timelines of the file use."""
    used: dict[str, set[str]] = {}
    for name in z.namelist():
        if not name.startswith(("xl/slicerCaches/", "xl/timelineCaches/")) or not name.endswith(
            ".xml"
        ):
            continue
        root = ET.fromstring(z.read(name))
        source = root.get("sourceName", "")
        for node in root.iter():
            cache_id = node.get("pivotCacheId")
            if cache_id is not None:
                used.setdefault(cache_id, set()).add(source)
    return used


def timeline_cache_ids(z: Any) -> set[str]:
    """The cache ids that timelines of the file use."""
    found: set[str] = set()
    for name in z.namelist():
        if name.startswith("xl/timelineCaches/") and name.endswith(".xml"):
            for node in ET.fromstring(z.read(name)).iter():
                if node.get("pivotCacheId") is not None:
                    found.add(node.get("pivotCacheId", ""))
    return found


# ---------------------------------------------------------------- cell styles


def style_map(styles_xml: bytes | None) -> dict[str, int]:
    """Number format code -> the index of a plain cell format that uses it, from styles.xml."""
    if styles_xml is None:
        return {"General": 0}
    root = ET.fromstring(styles_xml)
    codes = {int(n.get("numFmtId", "0")): n.get("formatCode", "") for n in root.iter(_M + "numFmt")}
    chosen: dict[int, tuple[int, int]] = {}  # numFmtId -> (rank, index)
    xfs = root.find(_M + "cellXfs")
    for index, xf in enumerate(xfs if xfs is not None else []):
        fmt = int(xf.get("numFmtId", "0"))
        plain = (
            xf.get("fontId", "0") == "0"
            and xf.get("fillId", "0") == "0"
            and xf.get("borderId", "0") == "0"
            and xf.find(_M + "alignment") is None
        )
        rank = 0 if plain else 1
        if fmt not in chosen or rank < chosen[fmt][0]:
            chosen[fmt] = (rank, index)
    out: dict[str, int] = {"General": 0}
    for fmt, (_, index) in chosen.items():
        code = codes.get(fmt)
        if code is None:
            code = BUILTIN_FORMATS.get(fmt)
        if code is not None:
            out.setdefault(code, index)
    return out


def _cell(ref: str, value: Any, kind: str, fmt: str, styles: dict[str, int]) -> str | None:
    """The XML of one cell, or None for an empty one."""
    if value is None:
        return None
    s = ""
    if fmt != "General":
        if fmt not in styles:
            raise RefreshRefused(
                f"The file has no cell style for the number format {fmt!r}, which the refreshed "
                "pivot needs. Refresh the pivot in Excel. Nothing was changed."
            )
        s = f' s="{styles[fmt]}"'
    if isinstance(value, bool):
        return f'<c r="{ref}"{s} t="b"><v>{int(value)}</v></c>'
    if isinstance(value, dt.datetime | dt.date):
        return f'<c r="{ref}"{s}><v>{_num(float(to_excel(value)))}</v></c>'
    if isinstance(value, int | float):
        if isinstance(value, float) and not math.isfinite(value):
            return None
        return f'<c r="{ref}"{s}><v>{_num(value)}</v></c>'
    text = str(value)
    if kind == "e" and text in _ERRORS:
        return f'<c r="{ref}"{s} t="e"><v>{text}</v></c>'
    space = ' xml:space="preserve"' if text != text.strip() or "\n" in text else ""
    return f'<c r="{ref}"{s} t="inlineStr"><is><t{space}>{escape(text)}</t></is></c>'


def _num(value: float | int) -> str:
    if isinstance(value, float) and value.is_integer() and abs(value) < 1e15:
        return str(int(value))
    return f"{value:.16g}" if isinstance(value, float) else str(value)


# ---------------------------------------------------------------- the sheet part

_ROW = re.compile(rb"<row\b([^>]*?)(?:/>|>(.*?)</row>)", re.S)
_CELL = re.compile(rb"<c\b([^>]*?)(?:/>|>(.*?)</c>)", re.S)
_REF = re.compile(rb'\sr="([A-Z]+)(\d+)"')


def patch_sheet(
    xml: bytes,
    boxes: list[tuple[int, int, int, int]],
    written: dict[tuple[int, int], str],
) -> bytes:
    """Replace the cells of the old pivot areas and the cells in ``written``. The rest stays.

    ``boxes`` are the areas the pivots covered before, (top, left, bottom, right) in sheet rows
    and columns. Their cells are removed, and ``written`` (mapping (row, column) to the XML of a
    new cell) is put in. A cell outside the old areas is touched only where a new one replaces it,
    so a cell that the pivot grows over keeps its style when nothing is written there.
    """
    start = xml.find(b"<sheetData")
    if start < 0:
        raise RefreshRefused("A sheet part has no sheetData element. Nothing was changed.")
    open_end = xml.index(b">", start) + 1
    if xml[open_end - 2 : open_end] == b"/>":
        head, body, tail = xml[:start], b"", xml[open_end:]
        head += b"<sheetData>"
        tail = b"</sheetData>" + tail
    else:
        close = xml.index(b"</sheetData>", open_end)
        head, body, tail = xml[:open_end], xml[open_end:close], xml[close:]

    def inside(row: int, col: int) -> bool:
        return (row, col) in written or any(
            t <= row <= b and left <= col <= r for t, left, b, r in boxes
        )

    rows: dict[int, tuple[bytes, list[tuple[int, bytes]], bool]] = {}
    order: list[int] = []
    for m in _ROW.finditer(body):
        ref = re.search(rb'\sr="(\d+)"', m.group(1))
        if ref is None:
            raise RefreshRefused("A row in a sheet part has no number. Nothing was changed.")
        number = int(ref.group(1))
        cells: list[tuple[int, bytes]] = []
        for found in _CELL.finditer(m.group(2) or b""):
            where = _REF.search(found.group(1))
            if where is None:
                raise RefreshRefused("A cell in a sheet part has no address. Nothing was changed.")
            cells.append((column_index_from_string(where.group(1).decode()), found.group(0)))
        rows[number] = (m.group(0), cells, False)
        order.append(number)

    touched_rows = {r for t, _, b, _ in boxes for r in range(t, b + 1)} | {r for r, _ in written}
    new_by_row: dict[int, list[tuple[int, bytes]]] = {}
    for (r, col), text in written.items():
        new_by_row.setdefault(r, []).append((col, text.encode()))
    out: dict[int, bytes] = {}
    for number in set(order) | set(new_by_row):
        if number not in touched_rows:
            out[number] = rows[number][0]
            continue
        original, cells, _ = rows.get(number, (b"", [], False))
        kept = [(c, t) for c, t in cells if not inside(number, c)]
        added = new_by_row.get(number, [])
        merged = sorted(kept + added, key=lambda item: item[0])
        if not original and not merged:
            continue
        attrs = re.match(rb"<row\b([^>]*?)(?:/?>)", original)
        attr_text = attrs.group(1) if attrs else b' r="%d"' % number
        attr_text = re.sub(rb'\sspans="[^"]*"', b"", attr_text).rstrip(b"/ ")
        if merged:
            out[number] = b"<row" + attr_text + b">" + b"".join(t for _, t in merged) + b"</row>"
        else:
            out[number] = b"<row" + attr_text + b"/>"
    body_new = b"".join(out[n] for n in sorted(out))
    result = head + body_new + tail
    return _widen_dimension(result, written)


def _widen_dimension(xml: bytes, written: dict[tuple[int, int], str]) -> bytes:
    m = re.search(rb'<dimension ref="([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?"\s*/>', xml)
    if m is None or not written:
        return xml
    c0 = column_index_from_string(m.group(1).decode())
    r0 = int(m.group(2))
    c1 = column_index_from_string((m.group(3) or m.group(1)).decode())
    r1 = int(m.group(4) or m.group(2))
    rows = [r for r, _ in written]
    cols = [c for _, c in written]
    c0, r0 = min(c0, min(cols)), min(r0, min(rows))
    c1, r1 = max(c1, max(cols)), max(r1, max(rows))
    ref = f"{get_column_letter(c0)}{r0}:{get_column_letter(c1)}{r1}"
    return xml[: m.start()] + f'<dimension ref="{ref}"/>'.encode() + xml[m.end() :]


def cell_xml(
    ws: Any, box: tuple[int, int, int, int], styles: dict[str, int]
) -> dict[tuple[int, int], str]:
    """The XML of every filled cell of the worksheet inside the box."""
    top, left, bottom, right = box
    out: dict[tuple[int, int], str] = {}
    for (r, c), cell in ws._cells.items():
        if top <= r <= bottom and left <= c <= right and cell.value is not None:
            text = _cell(
                f"{get_column_letter(c)}{r}", cell.value, cell.data_type, cell.number_format, styles
            )
            if text is not None:
                out[(r, c)] = text
    return out


def write_package(src: str, dest: str, replaced: dict[str, bytes]) -> None:
    """Copy ``src`` to ``dest`` with the parts in ``replaced`` changed. The rest is identical."""
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(dest, "w") as zout:
        for info in zin.infolist():
            data = replaced.get(info.filename)
            if data is None:
                data = zin.read(info.filename)
            clone = zipfile.ZipInfo(info.filename, info.date_time)
            clone.compress_type = info.compress_type
            clone.external_attr = info.external_attr
            clone.create_system = info.create_system
            zout.writestr(clone, data)


__all__ = [
    "PivotParts",
    "cell_xml",
    "carry_cache_extension",
    "carry_chart_formats",
    "extension_id",
    "carry_ids",
    "format_codes",
    "renumber_formats",
    "package_map",
    "patch_sheet",
    "shared_items",
    "slicer_fields",
    "style_map",
    "write_package",
]
