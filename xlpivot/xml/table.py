"""The pivot table definition part."""

from __future__ import annotations

from collections.abc import Collection
from typing import Any

from xlpivot.compute import Layout, distinct, sort_key
from xlpivot.model import SHOW_XML, PivotSpec
from xlpivot.selection import resolve
from xlpivot.source import Source
from xlpivot.xml import (
    CREATED_VERSION,
    HEADER,
    MAIN_NS,
    MIN_REFRESHABLE_VERSION,
    REFRESHED_VERSION,
    TABLE_EXT,
    esc,
)

_SUBTOTAL = {"count": "count", "average": "average", "min": "min", "max": "max"}


def _items(
    column: list[Any],
    subtotal: bool = True,
    shown: list[Any] | None = None,
    hidden: Collection[int] = (),
) -> str:
    """Pivot items in display order. Each points at a shared item by its position.

    A hidden item keeps its place in the list and is marked ``h="1"``.
    """
    shared = distinct(column)
    if shown is None:
        order = sorted(range(len(shared)), key=lambda j: sort_key(shared[j]))
    else:
        at = {v: j for j, v in enumerate(shared)}
        order = [at[v] for v in shown]
    inner = "".join(f'<item h="1" x="{j}"/>' if j in hidden else f'<item x="{j}"/>' for j in order)
    count = len(order)
    if subtotal:
        inner += '<item t="default"/>'
        count += 1
    return f'<items count="{count}">{inner}</items>'


def _x(position: int) -> str:
    return f'<x v="{position}"/>' if position else "<x/>"


def _i(*positions: int, kind: str = "", level: int = 0, data: int = 0) -> str:
    attrs = (f' t="{kind}"' if kind else "") + (f' r="{level}"' if level else "")
    attrs += f' i="{data}"' if data else ""
    return f"<i{attrs}>{''.join(_x(p) for p in positions)}</i>"


def _positions(column: list[Any], shown: list[Any]) -> dict[Any, int]:
    """Where each value sits among the pivot items as shown."""
    return {v: p for p, v in enumerate(shown)}


def table_xml(
    spec: PivotSpec,
    source: Source,
    layout: Layout,
    cache_id: int,
    location_ref: str,
    format_ids: tuple[int | None, ...] = (),
    auto_formatting: bool = True,
) -> bytes:
    """``pivotTableN.xml`` for the supported layouts."""
    selection = resolve(spec, source)
    axis: dict[str, str] = {}
    for names, kind in (
        (spec.rows, "axisRow"),
        (spec.columns, "axisCol"),
        (spec.filters, "axisPage"),
    ):
        for f in names:
            axis[f] = kind
    value_index = {source.index(f): k for k, (f, _) in enumerate(spec.values)}
    # Fields whose subtotal is off, and that have something under them to subtotal.
    off = {f for f in (*spec.rows[:-1], *spec.columns[:-1]) if not spec.subtotal(f)}

    # Excel lists the items of a field sorted by name, or sorted by value in name order and keeps
    # the order shown in rowItems.
    listed = {
        f: (None if (spec.sort_of(f) or ("", False))[1] else layout.order[f])
        for f in (*spec.rows, *spec.columns)
    }
    fields = []
    # Outside the compact layout Excel flags every field, on an axis or not, as not compact.
    form_flags = ""
    if spec.layout != "compact":
        form_flags = ' compact="0"' + (' outline="0"' if spec.layout == "tabular" else "")
    for i, (name, column, kinds) in enumerate(
        zip(source.headers, source.columns, source.kinds, strict=True)
    ):
        attrs = ""
        if name in axis:
            attrs += f' axis="{axis[name]}"'
        if i in value_index:
            attrs += ' dataField="1"'
        if name in axis:
            if "d" in kinds:
                attrs += f' numFmtId="{source.numfmt_ids[i] if source.numfmt_ids else 14}"'
            attrs += form_flags
            attrs += ' showAll="0"'
            chosen = spec.sort_of(name)
            if chosen is not None:
                attrs += f' sortType="{chosen[0]}"'
            if (
                name in spec.rows
                and spec.subtotal_position == "bottom"
                and spec.layout != "tabular"
            ):
                attrs += ' subtotalTop="0"'
            if name in off:
                attrs += ' defaultSubtotal="0"'
            fill = ""
            if spec.repeat_labels and name in spec.rows:
                fill = (
                    '<extLst><ext uri="{2946ED86-A175-432a-8AC1-64E0C546D7DE}"'
                    ' xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">'
                    '<x14:pivotField fillDownLabels="1"/></ext></extLst>'
                )
            scope = ""
            if chosen is not None and chosen[1]:
                scope = (
                    '<autoSortScope><pivotArea dataOnly="0" outline="0" fieldPosition="0">'
                    '<references count="1"><reference field="4294967294" count="1" selected="0">'
                    '<x v="0"/></reference></references></pivotArea></autoSortScope>'
                )
            glevel = source.group_level(name)
            if glevel is not None:
                n_items = len(source.group.items(glevel))
                inner = "".join(f'<item x="{j}"/>' for j in range(n_items))
                if name not in off:
                    inner += '<item t="default"/>'
                    n_items += 1
                items = f'<items count="{n_items}">{inner}</items>'
            else:
                picked = selection.picked.get(name)
                unpicked: Collection[int] = selection.hidden.get(name, ())
                if picked is not None and len(picked) > 1:
                    unpicked = set(range(len(distinct(column)))) - set(picked)
                    attrs = attrs.replace(
                        ' showAll="0"', ' multipleItemSelectionAllowed="1" showAll="0"'
                    )
                items = _items(column, name not in off, listed.get(name), unpicked)
            fields.append(f"<pivotField{attrs}>{items}{scope}{fill}</pivotField>")
        elif source.group is not None and name == source.group.field:
            date_fmt = source.numfmt_ids[i] if source.numfmt_ids else 14
            fields.append(
                f'<pivotField numFmtId="{date_fmt}" showAll="0">{_items(column)}</pivotField>'
            )
        else:
            fields.append(f'<pivotField{attrs}{form_flags} showAll="0"/>')

    n_vals = len(spec.values)
    pos = {
        f: _positions(
            source.columns[source.index(f)],
            layout.order[f]
            if listed[f] is not None
            else sorted(distinct(source.columns[source.index(f)]), key=sort_key),
        )
        for f in (*spec.rows, *spec.columns)
    }
    for f in pos:  # a grouped date level lists every group item, so positions follow that list
        glevel = source.group_level(f)
        if glevel is not None:
            pos[f] = {v: i for i, v in enumerate(source.group.items(glevel))}

    row_items: list[str] = []
    previous_leaf: tuple[int, ...] = ()
    for entry in layout.rows:
        if entry.kind == "grand":
            row_items.append(_i(0, kind="grand", data=entry.k))
        elif entry.kind == "none":
            row_items.append("<i/>")
        elif entry.kind == "item":
            depth = len(entry.key) - 1
            row_items.append(_i(pos[spec.rows[depth]][entry.key[-1]], level=depth))
        elif entry.kind == "subtotal":
            depth = len(entry.key) - 1
            row_items.append(
                _i(pos[spec.rows[depth]][entry.key[-1]], kind="default", level=depth, data=entry.k)
            )
        elif entry.kind == "leaf":
            xs = tuple(pos[f][v] for f, v in zip(spec.rows, entry.key, strict=True))
            shared = 0
            while shared < len(xs) - 1 and xs[shared] == (previous_leaf + (-1,) * 9)[shared]:
                shared += 1
            row_items.append(_i(*xs[shared:], level=shared))
            previous_leaf = xs
        elif entry.kind == "value" and spec.layout == "tabular":
            # Tabular lists the whole path, Values index included, sharing what the row above has.
            xs = (*(pos[f][v] for f, v in zip(spec.rows, entry.key, strict=True)), entry.k)
            shared = 0
            while shared < len(xs) - 1 and xs[shared] == (previous_leaf + (-1,) * 9)[shared]:
                shared += 1
            row_items.append(_i(*xs[shared:], level=shared, data=entry.k))
            previous_leaf = xs
        else:
            row_items.append(_i(entry.k, level=len(spec.rows), data=entry.k))

    col_field_ids = [source.index(f) for f in spec.columns]
    if n_vals > 1 and not spec.values_on_rows:
        col_field_ids.append(-2)
    cols = ""
    if col_field_ids:
        inner = "".join(f'<field x="{c}"/>' for c in col_field_ids)
        cols = f'<colFields count="{len(col_field_ids)}">{inner}</colFields>'

    col_items: list[str] = []
    if not spec.columns:
        if n_vals > 1 and not spec.values_on_rows:
            col_items = [_i(0)] + [_i(k, data=k) for k in range(1, n_vals)]
        else:
            col_items = ["<i/>"]
    else:
        with_values = n_vals > 1 and not spec.values_on_rows
        previous_col: tuple[int, ...] = ()
        for cp, k, kind in layout.cols:
            if kind == "grand":
                col_items.append(_i(0, kind="grand", data=k))
                previous_col = ()
                continue
            if kind == "sub":
                col_items.append(_i(pos[spec.columns[0]][cp[0]], kind="default", data=k))
                previous_col = ()
                continue
            xs = tuple(pos[f][v] for f, v in zip(spec.columns, cp, strict=True))
            if with_values:
                xs = (*xs, k)
            shared = 0
            while shared < min(len(xs), len(previous_col)) and xs[shared] == previous_col[shared]:
                shared += 1
            shared = min(shared, len(xs) - 1)
            col_items.append(_i(*xs[shared:], level=shared, data=k))
            previous_col = xs

    page = ""
    loc_page = ""
    if spec.filters:
        n = len(spec.filters)

        def page_field(f: str) -> str:
            only = selection.single(f)
            at = ""
            if only is not None:
                order = sorted(
                    range(len(distinct(source.columns[source.index(f)]))),
                    key=lambda j: sort_key(distinct(source.columns[source.index(f)])[j]),
                )
                at = f' item="{order.index(only)}"'
            return f'<pageField fld="{source.index(f)}"{at} hier="-1"/>'

        page_fields = "".join(page_field(f) for f in spec.filters)
        page = f'<pageFields count="{n}">{page_fields}</pageFields>'
        loc_page = f' rowPageCount="{n}" colPageCount="1"'

    data = []
    for k, (f, how) in enumerate(spec.values):
        sub = f' subtotal="{_SUBTOTAL[how]}"' if how in _SUBTOTAL else ""
        shown = spec.shows[k] if k < len(spec.shows) else None
        show = f' showDataAs="{SHOW_XML[shown]}"' if shown else ""
        fmt = format_ids[k] if k < len(format_ids) else None
        numfmt = f' numFmtId="{fmt}"' if fmt is not None else ""
        data.append(
            f'<dataField name="{esc(spec.data_caption(f, how))}" fld="{source.index(f)}"'
            f'{sub}{show} baseField="0" baseItem="0"{numfmt}/>'
        )

    totals = ""
    # Excel names these by what they total: rowGrandTotals is the bottom row, colGrandTotals the
    # right-hand column. Confirmed by refreshing files in Excel.
    if not spec.grand_total_row:
        totals += ' rowGrandTotals="0"'
    if not spec.grand_total_column:
        totals += ' colGrandTotals="0"'

    captions = ""
    if spec.row_header != "Row Labels":
        captions += f' rowHeaderCaption="{esc(spec.row_header)}"'
    if spec.column_header != "Column Labels":
        captions += f' colHeaderCaption="{esc(spec.column_header)}"'
    row_ids = [source.index(f) for f in spec.rows]
    if spec.values_on_rows:
        row_ids.append(-2)
    row_fields = (
        f'<rowFields count="{len(row_ids)}">'
        + "".join(f'<field x="{r}"/>' for r in row_ids)
        + "</rowFields>"
        if row_ids
        else ""
    )
    on_rows = ' dataOnRows="1"' if spec.values_on_rows else ""
    if spec.layout == "compact":
        form = ' indent="0" outline="1" outlineData="1"'
    elif spec.layout == "outline":
        form = ' indent="0" compact="0" outline="1" outlineData="1" compactData="0"'
    else:
        form = ' indent="0" compact="0" compactData="0"'
    if spec.classic:
        form += ' gridDropZones="1"'
    auto = ' useAutoFormatting="1"' if auto_formatting else ""
    xml = (
        f'{HEADER}<pivotTableDefinition xmlns="{MAIN_NS}" name="{esc(spec.name)}"'
        f' cacheId="{cache_id}"{on_rows} applyNumberFormats="0" applyBorderFormats="0"'
        ' applyFontFormats="0" applyPatternFormats="0" applyAlignmentFormats="0"'
        ' applyWidthHeightFormats="1" dataCaption="Values"'
        f' updatedVersion="{REFRESHED_VERSION}" minRefreshableVersion="{MIN_REFRESHABLE_VERSION}"'
        f'{auto} itemPrintTitles="1" createdVersion="{CREATED_VERSION}"'
        f'{form} multipleFieldFilters="0"{totals}{captions}>'
        f'<location ref="{location_ref}" firstHeaderRow="{layout.first_header_row}"'
        f' firstDataRow="{layout.first_data_row}" firstDataCol="{layout.n_label_cols}"{loc_page}/>'
        f'<pivotFields count="{len(fields)}">{"".join(fields)}</pivotFields>'
        f"{row_fields}"
        f'<rowItems count="{len(row_items)}">{"".join(row_items)}</rowItems>'
        f"{cols}"
        f'<colItems count="{len(col_items)}">{"".join(col_items)}</colItems>'
        f"{page}"
        f'<dataFields count="{len(data)}">{"".join(data)}</dataFields>'
        f'<pivotTableStyleInfo name="{spec.style}" showRowHeaders="1" showColHeaders="1"'
        ' showRowStripes="0" showColStripes="0" showLastColumn="1"/>'
        f"{TABLE_EXT}</pivotTableDefinition>"
    )
    return xml.encode("utf-8")
