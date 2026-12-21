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


def _items(column: list[Any]) -> str:
    """Pivot items in display order. Each points at a shared item by its position."""
    shared = distinct(column)
    order = sorted(range(len(shared)), key=lambda j: sort_key(shared[j]))
    inner = "".join(f'<item x="{j}"/>' for j in order) + '<item t="default"/>'
    return f'<items count="{len(order) + 1}">{inner}</items>'


def _row_item(position: int, kind: str = "") -> str:
    attr = f' t="{kind}"' if kind else ""
    x = f' v="{position}"' if position else ""
    return f"<i{attr}><x{x}/></i>"


def table_xml(
    spec: PivotSpec, source: Source, layout: Layout, cache_id: int, location_ref: str
) -> bytes:
    """``pivotTableN.xml`` for the supported layouts."""
    axis = {spec.rows[0]: "axisRow"}
    if spec.columns:
        axis[spec.columns[0]] = "axisCol"
    for f in spec.filters:
        axis[f] = "axisPage"
    value_index = {source.index(f): k for k, (f, _) in enumerate(spec.values)}

    fields = []
    for i, (name, column) in enumerate(zip(source.headers, source.columns, strict=True)):
        attrs = ""
        if name in axis:
            attrs += f' axis="{axis[name]}"'
        if i in value_index:
            attrs += ' dataField="1"'
        if name in axis:
            fields.append(f'<pivotField{attrs} showAll="0">{_items(column)}</pivotField>')
        else:
            fields.append(f'<pivotField{attrs} showAll="0"/>')

    n_rows = len(layout.row_items)
    row_items = [_row_item(p) for p in range(n_rows)]
    if spec.grand_total_row:
        row_items.append(_row_item(0, "grand"))

    cols = ""
    if spec.columns:
        col_items = [_row_item(p) for p in range(len(layout.col_items))]
        if spec.grand_total_column:
            col_items.append(_row_item(0, "grand"))
        cols = f'<colFields count="1"><field x="{source.index(spec.columns[0])}"/></colFields>'
    elif len(spec.values) > 1:
        col_items = ["<i><x/></i>"] + [
            f'<i i="{k}"><x v="{k}"/></i>' for k in range(1, len(spec.values))
        ]
        cols = '<colFields count="1"><field x="-2"/></colFields>'
    else:
        col_items = ["<i/>"]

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
    for f, how in spec.values:
        sub = f' subtotal="{_SUBTOTAL[how]}"' if how in _SUBTOTAL else ""
        data.append(
            f'<dataField name="{esc(spec.data_caption(f, how))}" fld="{source.index(f)}"'
            f'{sub} baseField="0" baseItem="0"/>'
        )

    totals = ""
    # Excel names these by what they total: rowGrandTotals is the bottom row, colGrandTotals the
    # right-hand column. Confirmed by refreshing files in Excel.
    if not spec.grand_total_row:
        totals += ' rowGrandTotals="0"'
    if not spec.grand_total_column:
        totals += ' colGrandTotals="0"'

    xml = (
        f'{HEADER}<pivotTableDefinition xmlns="{MAIN_NS}" name="{esc(spec.name)}"'
        f' cacheId="{cache_id}" applyNumberFormats="0" applyBorderFormats="0"'
        ' applyFontFormats="0" applyPatternFormats="0" applyAlignmentFormats="0"'
        ' applyWidthHeightFormats="1" dataCaption="Values"'
        f' updatedVersion="{REFRESHED_VERSION}" minRefreshableVersion="{MIN_REFRESHABLE_VERSION}"'
        f' useAutoFormatting="1" itemPrintTitles="1" createdVersion="{CREATED_VERSION}"'
        f' indent="0" outline="1" outlineData="1" multipleFieldFilters="0"{totals}>'
        f'<location ref="{location_ref}" firstHeaderRow="{layout.first_header_row}"'
        f' firstDataRow="{layout.first_data_row}" firstDataCol="1"{loc_page}/>'
        f'<pivotFields count="{len(fields)}">{"".join(fields)}</pivotFields>'
        f'<rowFields count="1"><field x="{source.index(spec.rows[0])}"/></rowFields>'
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
