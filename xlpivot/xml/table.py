"""The pivot table definition part."""

from __future__ import annotations

from typing import Any

from xlpivot.compute import Layout, distinct, sort_key
from xlpivot.model import PivotSpec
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


def _items(column: list[Any], subtotal: bool = True) -> str:
    """Pivot items in display order. Each points at a shared item by its position."""
    shared = distinct(column)
    order = sorted(range(len(shared)), key=lambda j: sort_key(shared[j]))
    inner = "".join(f'<item x="{j}"/>' for j in order)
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


def _positions(column: list[Any]) -> dict[Any, int]:
    """Where each value sits among the sorted pivot items."""
    return {v: p for p, v in enumerate(sorted(distinct(column), key=sort_key))}


def table_xml(
    spec: PivotSpec,
    source: Source,
    layout: Layout,
    cache_id: int,
    location_ref: str,
    format_ids: tuple[int | None, ...] = (),
) -> bytes:
    """``pivotTableN.xml`` for the supported layouts."""
    axis: dict[str, str] = {}
    for names, kind in (
        (spec.rows, "axisRow"),
        (spec.columns, "axisCol"),
        (spec.filters, "axisPage"),
    ):
        for f in names:
            axis[f] = kind
    value_index = {source.index(f): k for k, (f, _) in enumerate(spec.values)}
    outer_row = spec.rows[0] if len(spec.rows) == 2 and not spec.subtotals else None

    fields = []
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
            attrs += ' showAll="0"'
            if name == outer_row:
                attrs += ' defaultSubtotal="0"'
            fields.append(f"<pivotField{attrs}>{_items(column, name != outer_row)}</pivotField>")
        else:
            fields.append(f'<pivotField{attrs} showAll="0"/>')

    n_vals = len(spec.values)
    rpos = _positions(source.columns[source.index(spec.rows[0])])
    row_items: list[str] = []
    for outer, inners in layout.row_groups:
        row_items.append(_i(rpos[outer]))
        if inners:
            ipos = _positions(source.columns[source.index(spec.rows[1])])
            row_items.extend(_i(ipos[v], level=1) for v in inners)
    if spec.grand_total_row:
        row_items.append(_i(0, kind="grand"))

    col_field_ids = [source.index(f) for f in spec.columns]
    if n_vals > 1:
        col_field_ids.append(-2)
    cols = ""
    if col_field_ids:
        inner = "".join(f'<field x="{c}"/>' for c in col_field_ids)
        cols = f'<colFields count="{len(col_field_ids)}">{inner}</colFields>'

    col_items: list[str] = []
    if not spec.columns:
        if n_vals > 1:
            col_items = [_i(0)] + [_i(k, data=k) for k in range(1, n_vals)]
        else:
            col_items = ["<i/>"]
    else:
        opos = _positions(source.columns[source.index(spec.columns[0])])
        for outer, inners in layout.col_groups:
            if len(spec.columns) == 1:
                if n_vals == 1:
                    col_items.append(_i(opos[outer]))
                else:
                    col_items.append(_i(opos[outer], 0))
                    col_items.extend(_i(k, level=1, data=k) for k in range(1, n_vals))
            else:
                ipos = _positions(source.columns[source.index(spec.columns[1])])
                for n, v in enumerate(inners):
                    col_items.append(_i(opos[outer], ipos[v]) if n == 0 else _i(ipos[v], level=1))
                if spec.subtotals:
                    col_items.append(_i(opos[outer], kind="default"))
        if spec.grand_total_column:
            col_items.extend(_i(0, kind="grand", data=k) for k in range(n_vals))

    page = ""
    loc_page = ""
    if spec.filters:
        n = len(spec.filters)
        page_fields = "".join(
            f'<pageField fld="{source.index(f)}" hier="-1"/>' for f in spec.filters
        )
        page = f'<pageFields count="{n}">{page_fields}</pageFields>'
        loc_page = f' rowPageCount="{n}" colPageCount="1"'

    data = []
    for k, (f, how) in enumerate(spec.values):
        sub = f' subtotal="{_SUBTOTAL[how]}"' if how in _SUBTOTAL else ""
        fmt = format_ids[k] if k < len(format_ids) else None
        numfmt = f' numFmtId="{fmt}"' if fmt is not None else ""
        data.append(
            f'<dataField name="{esc(spec.data_caption(f, how))}" fld="{source.index(f)}"'
            f'{sub} baseField="0" baseItem="0"{numfmt}/>'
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
    row_fields = "".join(f'<field x="{source.index(f)}"/>' for f in spec.rows)
    xml = (
        f'{HEADER}<pivotTableDefinition xmlns="{MAIN_NS}" name="{esc(spec.name)}"'
        f' cacheId="{cache_id}" applyNumberFormats="0" applyBorderFormats="0"'
        ' applyFontFormats="0" applyPatternFormats="0" applyAlignmentFormats="0"'
        ' applyWidthHeightFormats="1" dataCaption="Values"'
        f' updatedVersion="{REFRESHED_VERSION}" minRefreshableVersion="{MIN_REFRESHABLE_VERSION}"'
        f' useAutoFormatting="1" itemPrintTitles="1" createdVersion="{CREATED_VERSION}"'
        f' indent="0" outline="1" outlineData="1" multipleFieldFilters="0"{totals}{captions}>'
        f'<location ref="{location_ref}" firstHeaderRow="{layout.first_header_row}"'
        f' firstDataRow="{layout.first_data_row}" firstDataCol="1"{loc_page}/>'
        f'<pivotFields count="{len(fields)}">{"".join(fields)}</pivotFields>'
        f'<rowFields count="{len(spec.rows)}">{row_fields}</rowFields>'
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
