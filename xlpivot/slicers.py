"""Slicers: the buttons that filter the pivots (and the charts drawn from them) of one cache.

openpyxl cannot write slicers and drops them when it saves a workbook. ``add_slicer`` records a
request, and ``xlpivot.save`` adds the parts in a final pass over the saved file, in the form
Excel writes them.
"""

from __future__ import annotations

import html
import os
import re
import tempfile
import uuid
import zipfile
from collections.abc import Sequence
from typing import Any

from openpyxl.utils.cell import column_index_from_string, coordinate_from_string
from openpyxl.worksheet.worksheet import Worksheet

from xlpivot.api import PivotInfo
from xlpivot.compute import sort_key
from xlpivot.errors import PivotValidationError

_NS_SLICER = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
_NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
_T_SLICER = "http://schemas.microsoft.com/office/2007/relationships/slicer"
_T_CACHE = "http://schemas.microsoft.com/office/2007/relationships/slicerCache"
_T_DRAWING = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing"
_CT_SLICER = "application/vnd.ms-excel.slicer+xml"
_CT_CACHE = "application/vnd.ms-excel.slicerCache+xml"
_CT_DRAWING = "application/vnd.openxmlformats-officedocument.drawing+xml"
_URI_CACHES = "{BBE1A952-AA13-448e-AADC-164F8A28A991}"
_URI_LIST = "{A8765BA9-456A-4dab-B4F3-ACF838C121DE}"
_URI_CACHE_ID = "{725AE2AE-9491-48be-B2B4-4EB974FC3084}"
_NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
_NS_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
_NS_A14 = "http://schemas.microsoft.com/office/drawing/2010/main"
_NS_SLE = "http://schemas.microsoft.com/office/drawing/2010/slicer"
_EMU = 360000  # per centimetre
_X14 = 'xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"'
_HEADER = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
_ROOT_EXTRA = (
    'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
    'mc:Ignorable="x xr10" '
    'xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
    'xmlns:xr10="http://schemas.microsoft.com/office/spreadsheetml/2016/revision10"'
)
_CACHE_ID_BASE = 2_100_000_000


def add_slicer(
    ws: Worksheet,
    info: PivotInfo,
    field: str,
    *,
    anchor: str = "H3",
    connect: Sequence[PivotInfo] = (),
    caption: str | None = None,
    width: float = 5.0,
    height: float = 6.7,
) -> None:
    """Put a slicer on ``ws`` that filters the pivot ``info`` and any pivot in ``connect``.

    A slicer is a set of buttons, one for each item of ``field``. Selecting buttons in Excel
    filters every connected pivot, and every chart drawn from one. The pivots must be built on
    the same source and be grouped the same way, so that they share one pivot cache. ``field`` is
    a field of that source, or the name of a grouped date field such as ``"Months (Date)"``.
    The slicer starts with the items its pivots show: to start with some items off, hide them
    in the pivot with ``hide_items`` or ``filter_values`` of ``xlpivot.add``, so that the cells
    and the slicer agree. The slicer is written when the workbook is saved with ``xlpivot.save``.

    Parameters
    ----------
    ws : openpyxl worksheet
        Where the slicer is drawn.
    info : PivotInfo
        What ``xlpivot.add`` returned for the first pivot.
    field : str
        The field whose items are the buttons.
    anchor : str, default "H3"
        The cell of the top left corner.
    connect : sequence of PivotInfo
        Other pivots the slicer filters as well.
    caption : str or None
        The title of the slicer. None uses the field name.
    width, height : float
        The size in centimetres.

    Returns
    -------
    None

    Raises
    ------
    PivotValidationError
        The pivots do not share a cache, ``field`` is not in it, or the anchor or the size is
        not valid.
    """
    wb = ws.parent
    pivots = {p.name: p for s in wb.worksheets for p in s._pivots}
    names = [info.name, *(c.name for c in connect)]
    for name in names:
        if name not in pivots:
            raise PivotValidationError(f"There is no pivot named {name!r} in this workbook.")
    caches = {id(pivots[n].cache) for n in names}
    if len(caches) != 1:
        raise PivotValidationError(
            "A slicer connects pivots that share one source and one grouping. "
            f"These pivots do not: {', '.join(names)}."
        )
    fields = [str(h) for h in pivots[info.name].cache.source.headers]
    if field not in fields:
        raise PivotValidationError(
            f"{field!r} is not a field of the pivot cache. The fields are: {', '.join(fields)}."
        )
    # a slicer reads the items of its field from the cache, so the field is written with shared
    # items, like a field on an axis
    source = pivots[info.name].cache.source
    levels = set(source.group.names()) if source.group else set()
    if field not in levels:  # a grouped date field carries its own items
        pivots[info.name].cache.axis_fields.setdefault(field, None)
    if width <= 0 or height <= 0:
        raise PivotValidationError("A slicer needs a width and a height above zero.")
    try:
        coordinate_from_string(anchor)
    except Exception as exc:
        raise PivotValidationError(f"{anchor!r} is not a cell such as 'H3'.") from exc
    wb.__dict__.setdefault("_xlpivot_slicers", []).append(
        {
            "sheet": ws.title,
            "anchor": anchor,
            "field": field,
            "pivots": names,
            "caption": caption or field,
            "width": width,
            "height": height,
        }
    )


# ---------------------------------------------------------------- the pass over the file


def _attr(tag: str, name: str) -> str | None:
    m = re.search(rf'\b{name}="([^"]*)"', tag)
    return html.unescape(m.group(1)) if m else None


def _rels(parts: dict[str, bytes], base: str) -> dict[str, tuple[str, str]]:
    """Relationships of a part: id -> (type, absolute target)."""
    folder, _, name = base.rpartition("/")
    data = parts.get(f"{folder}/_rels/{name}.rels")
    out: dict[str, tuple[str, str]] = {}
    if data is None:
        return out
    for tag in re.findall(r"<Relationship\b[^>]*>", data.decode()):
        target = _attr(tag, "Target") or ""
        if target.startswith("/"):
            path = target[1:]
        else:
            stack = folder.split("/")
            for piece in target.split("/"):
                if piece == "..":
                    stack.pop()
                elif piece != ".":
                    stack.append(piece)
            path = "/".join(stack)
        out[_attr(tag, "Id") or ""] = (_attr(tag, "Type") or "", path)
    return out


def _add_rel(parts: dict[str, bytes], base: str, rel_type: str, target: str) -> str:
    """Add a relationship to ``base`` (target relative to its folder) and return its id."""
    folder, _, name = base.rpartition("/")
    rels_name = f"{folder}/_rels/{name}.rels"
    data = parts.get(rels_name, f'{_HEADER}<Relationships xmlns="{_REL}"></Relationships>'.encode())
    text = data.decode()
    ids = [int(i) for i in re.findall(r'Id="rId(\d+)"', text)]
    rid = f"rId{max(ids, default=0) + 1}"
    rel = f'<Relationship Id="{rid}" Type="{rel_type}" Target="{target}"/>'
    parts[rels_name] = text.replace("</Relationships>", rel + "</Relationships>").encode()
    return rid


def _override(parts: dict[str, bytes], part: str, content_type: str) -> None:
    text = parts["[Content_Types].xml"].decode()
    tag = f'<Override PartName="/{part}" ContentType="{content_type}"/>'
    parts["[Content_Types].xml"] = text.replace("</Types>", tag + "</Types>").encode()


def _uid(*key: str) -> str:
    return "{" + str(uuid.uuid5(uuid.NAMESPACE_URL, "xlpivot/" + "/".join(key))).upper() + "}"


def _field_blocks(xml: str) -> list[re.Match[str]]:
    return list(re.finditer(r"<pivotField(?=[\s/>])[^>]*?(?:/>|>.*?</pivotField>)", xml, re.DOTALL))


def _typed(tag: str, text: str) -> Any:
    if tag == "n":
        try:
            return float(text)
        except ValueError:
            return text
    return text


def _slicer_item(x: int, hidden: bool, no_data: bool) -> str:
    """One ``<i>`` of a slicer cache: selected unless hidden, and marked when it has no data."""
    return f'<i x="{x}"' + ("" if hidden else ' s="1"') + (' nd="1"' if no_data else "") + "/>"


def _no_data(labels: list[Any]) -> set[int]:
    """Indexes of the ``<date`` and ``>date`` items that Excel adds around a grouped date.

    They hold no records unless the data goes outside the range, so the slicer marks them as
    having no data and does not list them.
    """
    last = len(labels) - 1
    return {
        i
        for i in (0, last)
        if last > 0 and isinstance(labels[i], str) and labels[i][:1] in ("<", ">")
    }


def _cache_field(cache_xml: str, name: str) -> tuple[int, list[Any]]:
    """Index of the cache field ``name`` and the labels of its items."""
    blocks = re.findall(r"<cacheField\b.*?</cacheField>", cache_xml, re.DOTALL)
    for i, block in enumerate(blocks):
        if _attr(block, "name") == name:
            group = re.search(r"<groupItems\b.*?</groupItems>", block, re.DOTALL)
            shared = re.search(r"<sharedItems\b.*?</sharedItems>", block, re.DOTALL)
            found = group or shared
            source = found.group(0) if found else ""
            found_items = re.findall(r'<([a-z])\s+v="([^"]*)"', source)
            return i, [_typed(tag, html.unescape(v)) for tag, v in found_items]
    raise PivotValidationError(f"{name!r} is not a field of the pivot cache.")


def _set_cache_id(cache_xml: str, number: int) -> str:
    """Give the cache the id that slicers use, replacing the empty extension of that kind."""
    cache_xml = re.sub(
        rf'<ext\b[^>]*uri="\{_URI_CACHE_ID}"[^>]*><x14:pivotCacheDefinition\s*/></ext>',
        "",
        cache_xml,
    )
    cache_xml = cache_xml.replace("<extLst></extLst>", "")
    ext = (
        f'<ext uri="{_URI_CACHE_ID}" {_X14}>'
        f'<x14:pivotCacheDefinition pivotCacheId="{number}"/></ext>'
    )
    if "</extLst>" in cache_xml:
        return cache_xml.replace("</extLst>", ext + "</extLst>")
    return cache_xml.replace(
        "</pivotCacheDefinition>", f"<extLst>{ext}</extLst></pivotCacheDefinition>"
    )


def _cache_id(cache_xml: str) -> int | None:
    m = re.search(r'<x14:pivotCacheDefinition\s+pivotCacheId="(\d+)"', cache_xml)
    return int(m.group(1)) if m else None


def _items(block: str, values: list[Any]) -> list[tuple[int, bool]]:
    """The items of a pivot field as (shared index, hidden), without the default subtotal."""
    found = re.findall(r"<item\b[^>]*>", block)
    if not found:
        order = sorted(range(len(values)), key=lambda j: sort_key(values[j]))
        return [(i, False) for i in order]
    out = []
    for tag in found:
        if _attr(tag, "t") == "default":
            continue
        out.append((int(_attr(tag, "x") or 0), _attr(tag, "h") == "1"))
    return out


def _rebuild_field(block: str, items: list[tuple[int, bool]], multiple: bool) -> str:
    hidden = ' h="1"'
    xml = "".join(f'<item{hidden if h else ""} x="{x}"/>' for x, h in items)
    xml = f'<items count="{len(items) + 1}">{xml}<item t="default"/></items>'
    if "<items" in block:
        block = re.sub(r"<items\b.*?</items>", lambda _m: xml, block, flags=re.DOTALL)
    elif block.endswith("/>"):
        block = block[:-2] + f">{xml}</pivotField>"
    else:
        head_end = block.index(">") + 1
        block = block[:head_end] + xml + block[head_end:]
    block = re.sub(r'\s+multipleItemSelectionAllowed="\d"', "", block, count=1)
    if multiple:
        block = block.replace("<pivotField", '<pivotField multipleItemSelectionAllowed="1"', 1)
    return block


def write_slicers(path: str, specs: list[dict[str, Any]]) -> None:
    """Add the slicers in ``specs`` to the saved workbook at ``path``."""
    with zipfile.ZipFile(path) as z:
        order = z.namelist()
        parts = {n: z.read(n) for n in order}
    workbook = parts["xl/workbook.xml"].decode()
    wb_rels = _rels(parts, "xl/workbook.xml")
    sheet_ids: dict[str, str] = {}
    sheet_parts: dict[str, str] = {}
    for tag in re.findall(r"<sheet\b[^>]*>", workbook):
        name = _attr(tag, "name") or ""
        sheet_ids[name] = _attr(tag, "sheetId") or ""
        sheet_parts[name] = wb_rels[_attr(tag, "r:id") or ""][1]
    pivot_part: dict[str, str] = {}
    pivot_sheet: dict[str, str] = {}
    for title, sheet_part in sheet_parts.items():
        for _type, target in _rels(parts, sheet_part).values():
            if "/pivotTables/" in target:
                head = re.search(r"<pivotTableDefinition\b[^>]*>", parts[target].decode())
                pivot_name = _attr(head.group(0), "name") if head else None
                pivot_part[pivot_name or ""] = target
                pivot_sheet[pivot_name or ""] = title

    cache_part: dict[str, str] = {}
    for name, part in pivot_part.items():
        for _type, target in _rels(parts, part).values():
            if "/pivotCache/pivotCacheDefinition" in target:
                cache_part[name] = target

    used_names: set[str] = set()
    used_caches: set[str] = set()
    cache_numbers: dict[str, int] = {}
    new_caches: list[tuple[str, str]] = []  # (slicer cache name, part)
    per_sheet: dict[str, list[dict[str, Any]]] = {}
    for index, spec in enumerate(specs, start=1):
        names = spec["pivots"]
        first = names[0]
        defs = {cache_part[n] for n in names}
        if len(defs) != 1:
            raise PivotValidationError("The pivots of a slicer must share one pivot cache.")
        definition = next(iter(defs))
        cache_xml = parts[definition].decode()
        field_index, labels = _cache_field(cache_xml, spec["field"])
        if not labels:
            raise PivotValidationError(
                f"{spec['field']!r} has no items to show as buttons in a slicer."
            )
        number = _cache_id(cache_xml)
        if number is None:
            number = cache_numbers.get(definition) or _CACHE_ID_BASE + len(cache_numbers) + 1
            cache_xml = _set_cache_id(cache_xml, number)
            parts[definition] = cache_xml.encode()
        cache_numbers[definition] = number

        hidden_state: list[tuple[int, bool]] = []
        for n in names:
            text = parts[pivot_part[n]].decode()
            blocks = _field_blocks(text)
            if field_index >= len(blocks):
                raise PivotValidationError(f"Pivot {n!r} has no field {spec['field']!r}.")
            m = blocks[field_index]
            items = _items(m.group(0), labels)
            shown = sum(not h for _x, h in items)
            multiple = 1 < shown < len(items)
            block = _rebuild_field(m.group(0), items, multiple)
            text = text[: m.start()] + block + text[m.end() :]
            parts[pivot_part[n]] = text.encode()
            if n == first:
                hidden_state = items

        base = re.sub(r"[^\w]", "_", spec["field"]).strip("_") or "Field"
        cache_name = f"Slicer_{base}"
        suffix = 0
        while cache_name in used_caches:
            suffix += 1
            cache_name = f"Slicer_{base}{suffix}"
        used_caches.add(cache_name)
        caption = spec["caption"]
        slicer_name = caption
        suffix = 0
        while slicer_name in used_names:
            suffix += 1
            slicer_name = f"{caption} {suffix}"
        used_names.add(slicer_name)

        tables = "".join(
            f'<pivotTable tabId="{sheet_ids[pivot_sheet[n]]}" name="{html.escape(n)}"/>'
            for n in names
        )
        empty = _no_data(labels)
        rows = "".join(_slicer_item(x, h, x in empty) for x, h in hidden_state)
        missing = ' showMissing="0"' if empty else ""
        cache_body = (
            f'{_HEADER}<slicerCacheDefinition xmlns="{_NS_SLICER}" {_ROOT_EXTRA} '
            f'name="{cache_name}" xr10:uid="{_uid("cache", str(index), spec["field"])}" '
            f'sourceName="{html.escape(spec["field"])}"><pivotTables>{tables}</pivotTables>'
            f'<data><tabular pivotCacheId="{number}"{missing}>'
            f'<items count="{len(hidden_state)}">{rows}'
            "</items></tabular></data></slicerCacheDefinition>"
        )
        part = f"xl/slicerCaches/slicerCache{index}.xml"
        parts[part] = cache_body.encode()
        _override(parts, part, _CT_CACHE)
        new_caches.append((cache_name, part))
        spec = {**spec, "slicer_name": slicer_name, "cache_name": cache_name, "index": index}
        per_sheet.setdefault(spec["sheet"], []).append(spec)

    # workbook: relationships, extension list and the Excel defined names
    refs = ""
    for _cache_name, part in new_caches:
        rid = _add_rel(parts, "xl/workbook.xml", _T_CACHE, part.removeprefix("xl/"))
        refs += f'<x14:slicerCache r:id="{rid}" xmlns:r="{_NS_R}"/>'
    ext = f'<ext uri="{_URI_CACHES}" {_X14}><x14:slicerCaches>{refs}</x14:slicerCaches></ext>'
    workbook = parts["xl/workbook.xml"].decode()
    if "<extLst>" in workbook:
        workbook = workbook.replace("<extLst>", "<extLst>" + ext, 1)
    else:
        workbook = workbook.replace("</workbook>", f"<extLst>{ext}</extLst></workbook>")
    names_xml = "".join(f'<definedName name="{c}">#N/A</definedName>' for c, _p in new_caches)
    if "<definedNames/>" in workbook:
        workbook = workbook.replace("<definedNames/>", f"<definedNames>{names_xml}</definedNames>")
    elif "</definedNames>" in workbook:
        workbook = workbook.replace("</definedNames>", names_xml + "</definedNames>")
    else:
        workbook = workbook.replace(
            "<calcPr", f"<definedNames>{names_xml}</definedNames><calcPr", 1
        )
    parts["xl/workbook.xml"] = workbook.encode()

    for sheet_title, group in per_sheet.items():
        _write_sheet_slicers(parts, sheet_parts[sheet_title], group, len(new_caches))

    replace_package(path, [*order, *[n for n in parts if n not in order]], parts)


def replace_package(path: str, names: Sequence[str], parts: dict[str, bytes]) -> None:
    """Write the parts to a private new file next to ``path``, then put it in place of ``path``."""
    fd, tmp = tempfile.mkstemp(suffix=".xlsx", dir=os.path.dirname(os.path.abspath(path)))
    os.close(fd)
    try:
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as out:
            for n in names:
                out.writestr(n, parts[n])
        os.replace(tmp, path)
    finally:
        if os.path.exists(tmp):
            os.unlink(tmp)


def carry_slicer_selection(
    slicer_caches: dict[str, bytes],
    old_caches: dict[str, bytes],
    new_caches: dict[str, bytes],
    tables: dict[str, bytes],
    pivot_parts: dict[str, str],
) -> dict[str, bytes]:
    """Bring slicer caches and their pivots up to the items of a refreshed cache.

    ``slicer_caches`` are the slicer cache parts of the file, ``old_caches`` and ``new_caches`` the
    pivot cache definitions before and after the refresh (by part name), ``tables`` the new pivot
    table definitions (by part name) and ``pivot_parts`` maps a pivot's name to its table part.
    Every connected pivot gets a full item list for the field, on an axis or not, because a slicer
    points into it and Excel cannot open the file without it. Items are matched by value. An item
    that stays keeps its selection. An item that is new is
    selected when every item was selected before, and not selected otherwise, as Excel does after
    a refresh. An item that is gone is dropped. Returns the parts that changed: the slicer caches
    and the pivot tables whose field items were rewritten.
    """
    from xlpivot.patch import extension_id

    by_id = {extension_id(xml): part for part, xml in new_caches.items() if extension_id(xml)}
    changed: dict[str, bytes] = {}
    for name, blob in slicer_caches.items():
        text = blob.decode()
        field = html.unescape(_attr(text, "sourceName") or "")
        found = re.search(r'pivotCacheId="(\d+)"', text)
        part = by_id.get(found.group(1)) if found else None
        if part is None or part not in old_caches:
            continue
        index, old_labels = _cache_field(old_caches[part].decode(), field)
        index, new_labels = _cache_field(new_caches[part].decode(), field)
        chosen = {
            old_labels[int(_attr(tag, "x") or 0)]
            for tag in re.findall(r"<i\b[^>]*>", text)
            if _attr(tag, "s") == "1" and int(_attr(tag, "x") or 0) < len(old_labels)
        }
        everything = len(chosen) == len(old_labels)
        wanted = [(label in chosen) if label in old_labels else everything for label in new_labels]
        first: list[tuple[int, bool]] = []
        for pivot in re.findall(r'<pivotTable\b[^>]*name="([^"]*)"', text):
            table = pivot_parts.get(html.unescape(pivot))
            if table is None or table not in tables:
                continue
            xml = changed.get(table, tables[table]).decode()
            blocks = _field_blocks(xml)
            if index >= len(blocks):
                continue
            m = blocks[index]
            items = [(x, not wanted[x]) for x, _hidden in _items(m.group(0), new_labels)]
            shown = sum(not h for _x, h in items)
            block = _rebuild_field(m.group(0), items, 1 < shown < len(items))
            changed[table] = (xml[: m.start()] + block + xml[m.end() :]).encode()
            first = first or items
        empty = _no_data(new_labels)
        rows = "".join(_slicer_item(x, h, x in empty) for x, h in first)
        replacement = f'<items count="{len(first)}">{rows}</items>'
        start = text.index("<items")
        text = text[:start] + replacement + text[text.index("</items>", start) + len("</items>") :]
        changed[name] = text.encode()
    return changed


_AFTER_DRAWING = (
    "legacyDrawing",
    "legacyDrawingHF",
    "drawingHF",
    "picture",
    "oleObjects",
    "controls",
    "webPublishItems",
    "tableParts",
    "extLst",
)


def _write_sheet_slicers(
    parts: dict[str, bytes], sheet_part: str, group: list[dict[str, Any]], _total: int
) -> None:
    sheet = parts[sheet_part].decode()
    rels = _rels(parts, sheet_part)
    drawing = next((t for ty, t in rels.values() if ty == _T_DRAWING), None)
    if drawing is None:
        number = 1
        while f"xl/drawings/drawing{number}.xml" in parts:
            number += 1
        drawing = f"xl/drawings/drawing{number}.xml"
        parts[drawing] = (
            f'{_HEADER}<wsDr xmlns="http://schemas.openxmlformats.org/drawingml/2006/'
            'spreadsheetDrawing"></wsDr>'
        ).encode()
        _override(parts, drawing, _CT_DRAWING)
        rid = _add_rel(parts, sheet_part, _T_DRAWING, "../drawings/" + drawing.rsplit("/", 1)[1])
        tag = f'<drawing xmlns:r="{_NS_R}" r:id="{rid}"/>'
        at = len(sheet) - len("</worksheet>")
        for name in _AFTER_DRAWING:
            m = re.search(rf"<{name}\b", sheet)
            if m:
                at = min(at, m.start())
        sheet = sheet[:at] + tag + sheet[at:]
    text = parts[drawing].decode()
    ids = [int(i) for i in re.findall(r'<(?:xdr:)?cNvPr\s+id="(\d+)"', text)]
    next_id = max(ids, default=1) + 1
    anchors = ""
    for spec in group:
        col_letters, row = coordinate_from_string(spec["anchor"])
        col = column_index_from_string(col_letters) - 1
        cx, cy = int(spec["width"] * _EMU), int(spec["height"] * _EMU)
        name = html.escape(spec["slicer_name"], quote=True)
        anchors += (
            f'<oneCellAnchor xmlns:a="{_NS_A}" xmlns:mc="{_NS_MC}"><from><col>{col}</col>'
            f"<colOff>0</colOff><row>{row - 1}</row><rowOff>0</rowOff></from>"
            f'<ext cx="{cx}" cy="{cy}"/><mc:AlternateContent>'
            f'<mc:Choice xmlns:a14="{_NS_A14}" Requires="a14">'
            f'<graphicFrame macro=""><nvGraphicFramePr><cNvPr id="{next_id}" name="{name}"/>'
            '<cNvGraphicFramePr/></nvGraphicFramePr><xfrm><a:off x="0" y="0"/>'
            '<a:ext cx="0" cy="0"/></xfrm><a:graphic>'
            '<a:graphicData uri="http://schemas.microsoft.com/office/drawing/2010/slicer">'
            f'<sle:slicer xmlns:sle="{_NS_SLE}" name="{name}"/>'
            "</a:graphicData></a:graphic></graphicFrame></mc:Choice>"
            '<mc:Fallback><sp macro="" textlink=""><nvSpPr><cNvPr id="0" name=""/>'
            '<cNvSpPr><a:spLocks noTextEdit="1"/></cNvSpPr></nvSpPr>'
            f'<spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
            '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></spPr>'
            "<txBody><a:bodyPr/><a:p><a:r><a:t>"
            "This shape represents a slicer. Slicers are supported in Excel 2010 or later."
            "</a:t></a:r></a:p></txBody></sp></mc:Fallback></mc:AlternateContent>"
            "<clientData/></oneCellAnchor>"
        )
        next_id += 1
    parts[drawing] = text.replace("</wsDr>", anchors + "</wsDr>").encode()

    number = 1
    while f"xl/slicers/slicer{number}.xml" in parts:
        number += 1
    slicer_part = f"xl/slicers/slicer{number}.xml"
    items = "".join(
        f'<slicer name="{html.escape(s["slicer_name"], quote=True)}" '
        f'xr10:uid="{_uid("slicer", str(s["index"]))}" cache="{s["cache_name"]}" '
        f'caption="{html.escape(s["caption"], quote=True)}" rowHeight="230716"/>'
        for s in group
    )
    parts[slicer_part] = (
        f'{_HEADER}<slicers xmlns="{_NS_SLICER}" {_ROOT_EXTRA}>{items}</slicers>'
    ).encode()
    _override(parts, slicer_part, _CT_SLICER)
    rid = _add_rel(parts, sheet_part, _T_SLICER, "../slicers/" + slicer_part.rsplit("/", 1)[1])
    ext = (
        f'<ext uri="{_URI_LIST}" {_X14}><x14:slicerList>'
        f'<x14:slicer r:id="{rid}" xmlns:r="{_NS_R}"/></x14:slicerList></ext>'
    )
    if "<extLst>" in sheet:
        sheet = sheet.replace("<extLst>", "<extLst>" + ext, 1)
    else:
        sheet = sheet.replace("</worksheet>", f"<extLst>{ext}</extLst></worksheet>")
    parts[sheet_part] = sheet.encode()


__all__ = ["add_slicer", "write_slicers"]
