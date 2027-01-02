"""Charts drawn from a pivot, tied to it so that they follow the pivot when it is refreshed."""

from __future__ import annotations

import re
from collections.abc import Sequence
from typing import Any

from openpyxl.chart import BarChart, LineChart, PieChart, Reference, Series
from openpyxl.chart.data_source import (
    AxDataSource,
    NumData,
    NumFmt,
    NumVal,
    StrData,
    StrRef,
    StrVal,
)
from openpyxl.chart.marker import Marker
from openpyxl.chart.pivot import PivotFormat, PivotSource
from openpyxl.chart.series import SeriesLabel
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.drawing.line import LineProperties
from openpyxl.utils import get_column_letter, range_boundaries
from openpyxl.worksheet.worksheet import Worksheet

from xlpivot.api import PivotInfo
from xlpivot.errors import PivotValidationError, UnsupportedPivotFeature

KINDS = ("column", "bar", "line", "pie")
_ALIASES = {"clustered_bar": "bar", "clustered bar": "bar", "clustered_column": "column"}
_HEX = re.compile(r"^#?[0-9A-Fa-f]{6}$")


def _sheet_name(name: str) -> str:
    return "'" + name.replace("'", "''") + "'" if not re.fullmatch(r"\w+", name) else name


def _number(value: Any) -> str:
    return (
        f"{value:.16g}" if isinstance(value, (int, float)) and not isinstance(value, bool) else "0"
    )


def _absolute(sheet: str, c0: int, r0: int, c1: int, r1: int) -> str:
    """``Sheet!$B$3`` or ``Sheet!$B$3:$B$4`` for a range, as Excel writes it."""
    first = f"${get_column_letter(c0)}${r0}"
    last = f"${get_column_letter(c1)}${r1}"
    return f"{_sheet_name(sheet)}!{first}" + (f":{last}" if (c0, r0) != (c1, r1) else "")


def add_chart(
    ws: Worksheet,
    info: PivotInfo,
    *,
    kind: str = "column",
    anchor: str = "H3",
    title: str | None = None,
    width: float = 16.0,
    height: float = 8.0,
    colors: Sequence[str] | None = None,
    legend: bool | None = None,
) -> Any:
    """Draw a chart of a pivot on ``ws``, tied to the pivot.

    The chart is a pivot chart: Excel draws it from the pivot, so it follows the pivot when the
    pivot is refreshed, filtered or changed. Its series come from the value cells of the pivot
    that ``add`` or ``build_report`` reported: one series for each value field, or for each item of
    a column field.

    Parameters
    ----------
    ws : openpyxl worksheet
        Where the chart goes. It can be any sheet of the workbook the pivot is in.
    info : PivotInfo
        What ``xlpivot.add`` or ``xlpivot.build_report`` returned for the pivot.
    kind : {"column", "bar", "line", "pie"}, default "column"
        ``"bar"`` (also ``"clustered_bar"``) draws horizontal bars. A pie chart needs a pivot
        with one value field and no column field.
    anchor : str, default "H3"
        The cell of the top left corner.
    title : str or None
        The chart title. None leaves the chart without one.
    width, height : float
        The size in centimetres.
    colors : sequence of str or None
        Hex colours, such as ``"1F4E79"``, for the series in turn (for a pie chart, the slices).
        None keeps Excel's colours.
    legend : bool or None
        Whether to show the legend. None shows it when there is more than one series, and for
        a pie chart.

    Returns
    -------
    The openpyxl chart object, already added to ``ws``.

    Raises
    ------
    UnsupportedPivotFeature
        The pivot has more than one row field, values on rows or no value cells, or a pie chart
        is asked of a pivot with more than one series. A chart needs one category axis with one
        label for each item.
    PivotValidationError
        ``kind`` or a colour is not valid.
    """
    kind = _ALIASES.get(kind, kind)
    if kind not in KINDS:
        raise PivotValidationError(f"kind must be one of {', '.join(KINDS)}. Found {kind!r}.")
    palette = [c.lstrip("#").upper() for c in colors or ()]
    for color in colors or ():
        if not isinstance(color, str) or not _HEX.match(color):
            raise PivotValidationError(
                f"A colour is six hex digits such as '1F4E79'. Found {color!r}."
            )
    if info.values is None or info.row_labels is None or not info.value_fields:
        raise UnsupportedPivotFeature("The pivot has no value cells to draw a chart from.")
    if info.values_on_rows:
        raise UnsupportedPivotFeature(
            "A chart needs the value captions in columns, so it cannot be drawn from a pivot "
            "with values_on_rows."
        )
    if info.row_fields != 1:
        raise UnsupportedPivotFeature(
            "A chart is drawn from a pivot with exactly one row field, so that each item of the "
            f"field is one category. This pivot has {info.row_fields}. Use a date grouped by "
            "one level, or one field."
        )
    source = ws.parent[info.sheet]
    label_c, label_top, _, label_bottom = range_boundaries(info.row_labels)
    _, pivot_top, _, pivot_bottom = range_boundaries(info.location)
    items = label_bottom - label_top + 1
    # Excel draws the series from the cells down to the last row of the pivot, so the grand total
    # row is part of the ranges although its point is not drawn. Anything shorter and Excel
    # drops the series when it opens the file. It also drops them when the series carry no
    # cached values, so the values the pivot cells hold now are written into the chart.
    cat_ref = _absolute(source.title, label_c, label_top, label_c, pivot_bottom)
    cat_points = [
        StrVal(idx=i, v=str(source.cell(label_top + i, label_c).value)) for i in range(items)
    ]
    series: list[Series] = []
    for refs in info.value_fields.values():
        for ref in refs:
            c0, r0, _, _ = range_boundaries(ref)
            first = _absolute(source.title, c0, pivot_top, c0, r0 - 1)
            number_format = source.cell(r0, c0).number_format or "General"
            points = [NumVal(idx=i, v=_number(source.cell(r0 + i, c0).value)) for i in range(items)]
            ser = Series(Reference(source, min_col=c0, min_row=r0, max_row=pivot_bottom))
            ser.val.numRef.f = _absolute(source.title, c0, r0, c0, pivot_bottom)
            ser.val.numRef.numCache = NumData(formatCode=number_format, ptCount=items, pt=points)
            title = source.cell(r0 - 1, c0).value
            ser.tx = SeriesLabel(
                strRef=StrRef(
                    f=first,
                    strCache=StrData(ptCount=1, pt=[StrVal(idx=0, v=str(title))]),
                )
            )
            ser.cat = AxDataSource(
                strRef=StrRef(f=cat_ref, strCache=StrData(ptCount=items, pt=cat_points))
            )
            series.append(ser)
    if kind == "pie" and len(series) != 1:
        raise UnsupportedPivotFeature(
            "A pie chart draws one series. This pivot has "
            f"{len(series)}: use one value field and no column field, or another kind."
        )

    if kind in ("column", "bar"):
        chart: Any = BarChart()
        chart.type = "col" if kind == "column" else "bar"
        chart.grouping = "clustered"
    elif kind == "line":
        chart = LineChart()
    else:
        chart = PieChart()
    for s in series:
        chart.series.append(s)
    for i, s in enumerate(series):
        if palette and kind != "pie":
            color = palette[i % len(palette)]
            s.graphicalProperties.solidFill = color
            s.graphicalProperties.line.solidFill = color
            if kind == "line":
                s.smooth = False
    if kind == "pie" and palette:
        from openpyxl.chart.series import DataPoint

        count = info.row_labels and (range_boundaries(info.row_labels)[3] - label_top + 1) or 0
        for i in range(count):
            point = DataPoint(idx=i)
            point.graphicalProperties.solidFill = palette[i % len(palette)]
            series[0].dPt.append(point)

    chart.roundedCorners = False
    if kind != "pie":
        # openpyxl 3.1 writes axes as deleted unless told otherwise, so no labels are drawn
        chart.x_axis.delete = False
        chart.y_axis.delete = False
        chart.x_axis.axPos, chart.y_axis.axPos = ("l", "b") if kind == "bar" else ("b", "l")
        chart.x_axis.tickLblPos = chart.y_axis.tickLblPos = "nextTo"
        chart.y_axis.majorGridlines.spPr = GraphicalProperties(
            ln=LineProperties(solidFill="D9D9D9")
        )
        chart.y_axis.numFmt = NumFmt(formatCode="General", sourceLinked=True)
    chart.title = title
    chart.width, chart.height = width, height
    chart.legend = (
        chart.legend
        if (legend if legend is not None else len(series) > 1 or kind == "pie")
        else None
    )
    if legend is not None and not legend:
        chart.legend = None
    chart.pivotSource = PivotSource(
        name=f"[Book1.xlsx]{_sheet_name(info.sheet)}!{info.name}", fmtId=0
    )
    chart.pivotFormats = [
        PivotFormat(idx=i, marker=Marker(symbol="none")) for i in range(len(series))
    ]
    ws.add_chart(chart, anchor)
    return chart


__all__ = ["KINDS", "add_chart"]
_ = SeriesLabel
