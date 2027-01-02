"""Charts drawn from a pivot, tied to it so that they follow the pivot when it is refreshed."""

from __future__ import annotations

import math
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
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.marker import Marker
from openpyxl.chart.pivot import PivotFormat, PivotSource
from openpyxl.chart.series import SeriesLabel
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.chart.text import RichText
from openpyxl.drawing.line import LineProperties
from openpyxl.drawing.text import (
    CharacterProperties,
    Paragraph,
    ParagraphProperties,
    RichTextProperties,
)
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


_GROUPING = {"clustered": "clustered", "stacked": "stacked", "percent": "percentStacked"}
_LEGEND = {"right": "r", "left": "l", "top": "t", "bottom": "b"}
_POSITIONS = {
    "column": {
        "outside_end": "outEnd",
        "inside_end": "inEnd",
        "center": "ctr",
        "inside_base": "inBase",
    },
    "line": {"above": "t", "below": "b", "left": "l", "right": "r", "center": "ctr"},
    "pie": {"best_fit": "bestFit", "outside_end": "outEnd", "inside_end": "inEnd", "center": "ctr"},
}
_POSITIONS["bar"] = _POSITIONS["column"]
_CONTENT = ("value", "category", "series", "percent")


def _check_options(
    kind: str,
    legend: bool | str | None,
    grouping: str,
    content: Sequence[str],
    position: str | None,
    y_min: float | None,
    y_max: float | None,
    rotation: int | None,
    gap: int | None,
    font_size: float | None,
    titles: tuple[str | None, str | None],
) -> None:
    if isinstance(legend, str) and legend not in _LEGEND:
        raise PivotValidationError(
            f"legend must be True, False or one of {', '.join(_LEGEND)}. Found {legend!r}."
        )
    if grouping not in _GROUPING:
        raise PivotValidationError(
            f"grouping must be one of {', '.join(_GROUPING)}. Found {grouping!r}."
        )
    if grouping != "clustered" and kind == "pie":
        raise PivotValidationError("grouping does not apply to a pie chart.")
    bad = [c for c in content if c not in _CONTENT]
    if bad or not content:
        raise PivotValidationError(
            f"label_content holds {', '.join(_CONTENT)}. Found {list(content)!r}."
        )
    if "percent" in content and kind != "pie":
        raise PivotValidationError("label_content 'percent' is only for a pie chart.")
    if position is not None and position not in _POSITIONS[kind]:
        raise PivotValidationError(
            f"label_position for a {kind} chart is one of {', '.join(_POSITIONS[kind])}. "
            f"Found {position!r}."
        )
    if y_min is not None and y_max is not None and y_min >= y_max:
        raise PivotValidationError(f"y_min ({y_min}) must be below y_max ({y_max}).")
    if rotation is not None and not -90 <= rotation <= 90:
        raise PivotValidationError(f"x_label_rotation is from -90 to 90. Found {rotation}.")
    if gap is not None and not 0 <= gap <= 500:
        raise PivotValidationError(f"gap_width is from 0 to 500. Found {gap}.")
    if font_size is not None and not 4 <= font_size <= 72:
        raise PivotValidationError(f"font_size is from 4 to 72 points. Found {font_size}.")
    if kind == "pie" and (
        any(titles) or y_min is not None or y_max is not None or rotation is not None
    ):
        raise PivotValidationError(
            "Axis titles, ranges and label rotation do not apply to a pie chart."
        )


def _text(size: float | None, rotation: int | None = None) -> Any:
    props = CharacterProperties(sz=int(size * 100)) if size else CharacterProperties()
    body = (
        RichTextProperties(rot=rotation * 60000) if rotation is not None else RichTextProperties()
    )
    return RichText(
        bodyPr=body,
        p=[
            Paragraph(pPr=ParagraphProperties(defRPr=props), endParaRPr=CharacterProperties(), r=[])
        ],
    )


def _labels(
    kind: str,
    content: Sequence[str],
    number_format: str | None,
    position: str | None,
    font_size: float | None,
) -> Any:
    labels = DataLabelList()
    labels.showVal = "value" in content
    labels.showCatName = "category" in content
    labels.showSerName = "series" in content
    labels.showPercent = "percent" in content
    labels.showLegendKey = False
    if number_format:
        labels.numFmt = number_format
    if position:
        labels.dLblPos = _POSITIONS[kind][position]
    if font_size:
        labels.txPr = _text(font_size)
    return labels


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
    legend: bool | str | None = None,
    x_title: str | None = None,
    y_title: str | None = None,
    data_labels: bool = False,
    label_content: Sequence[str] = ("value",),
    label_format: str | None = None,
    label_position: str | None = None,
    gridlines: bool = True,
    grouping: str = "clustered",
    y_min: float | None = None,
    y_max: float | None = None,
    y_format: str | None = None,
    x_label_rotation: int | None = None,
    gap_width: int | None = None,
    markers: bool = True,
    smooth: bool = False,
    font_size: float | None = None,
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
    legend : bool, str or None
        Whether to show the legend, or where: ``"right"``, ``"left"``, ``"top"`` or
        ``"bottom"``. None shows it (on the right) when there is more than one series, and for a
        pie chart.
    x_title, y_title : str or None
        Titles of the category axis and the value axis. For a bar chart the category axis is
        the vertical one. Not for a pie chart.
    data_labels : bool, default False
        Write the value of each point on the chart.
    label_content : sequence of str, default ("value",)
        What a data label shows: any of ``"value"``, ``"category"``, ``"series"``,
        ``"percent"`` (pie charts only).
    label_format : str or None
        Excel number format of the data labels, such as ``"#,##0"`` or ``"0.0%"``.
        None uses the format of the pivot cells.
    label_position : str or None
        ``"outside_end"``, ``"inside_end"``, ``"center"`` or ``"inside_base"`` for column and bar
        charts; ``"above"``, ``"below"``, ``"left"``, ``"right"`` or ``"center"`` for line
        charts; ``"best_fit"``, ``"outside_end"``, ``"inside_end"`` or ``"center"`` for pie
        charts. None lets Excel choose.
    gridlines : bool, default True
        Light horizontal gridlines behind a column, bar or line chart.
    grouping : {"clustered", "stacked", "percent"}, default "clustered"
        How series combine in a column, bar or line chart. ``"percent"`` stacks to 100 percent.
    y_min, y_max : float or None
        The range of the value axis. None lets Excel choose the top, and the bottom too for a
        line chart. Column and bar charts start at zero unless a value is negative.
    y_format : str or None
        Excel number format of the value axis labels, such as ``"#,##0"``. None uses the format
        of the pivot cells.
    x_label_rotation : int or None
        Angle of the category labels in degrees, from -90 to 90.
    gap_width : int or None
        Space between the bars of a column or bar chart, as a percentage of a bar, 0 to 500.
    markers : bool, default True
        Draw a marker at each point of a line chart.
    smooth : bool, default False
        Draw the lines of a line chart as curves.
    font_size : float or None
        Size in points of the axis labels, legend and data labels.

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
    _check_options(
        kind,
        legend,
        grouping,
        label_content,
        label_position,
        y_min,
        y_max,
        x_label_rotation,
        gap_width,
        font_size,
        (x_title, y_title),
    )
    if info.values is None or info.row_labels is None or not info.value_fields:
        raise UnsupportedPivotFeature(
            "a chart of a pivot with no value cells",
            message="The pivot has no value cells to draw a chart from.",
        )
    if info.values_on_rows:
        raise UnsupportedPivotFeature(
            "a chart of a pivot with values_on_rows",
            message="A chart needs the value captions in columns, so it cannot be drawn from a "
            "pivot with values_on_rows.",
        )
    if info.row_fields != 1:
        raise UnsupportedPivotFeature(
            "a chart of a pivot with several row fields",
            message="A chart is drawn from a pivot with exactly one row field, so that each "
            f"item of the field is one category. This pivot has {info.row_fields}. Use a date "
            "grouped by one level, or one field.",
        )
    source = ws.parent[info.sheet]
    label_c, label_top, _, label_bottom = range_boundaries(info.row_labels)
    _, pivot_top, _, _ = range_boundaries(info.location)
    items = label_bottom - label_top + 1
    # The series run over the item rows. Excel also needs cached values in the series, or it
    # drops them when it opens the file, so the values the pivot cells hold now are written in.
    cat_ref = _absolute(source.title, label_c, label_top, label_c, label_bottom)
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
            ser = Series(Reference(source, min_col=c0, min_row=r0, max_row=r0 + items - 1))
            ser.val.numRef.f = _absolute(source.title, c0, r0, c0, r0 + items - 1)
            ser.val.numRef.numCache = NumData(formatCode=number_format, ptCount=items, pt=points)
            series_name = source.cell(r0 - 1, c0).value
            ser.tx = SeriesLabel(
                strRef=StrRef(
                    f=first,
                    strCache=StrData(ptCount=1, pt=[StrVal(idx=0, v=str(series_name))]),
                )
            )
            ser.cat = AxDataSource(
                strRef=StrRef(f=cat_ref, strCache=StrData(ptCount=items, pt=cat_points))
            )
            series.append(ser)
    if kind == "pie" and len(series) != 1:
        raise UnsupportedPivotFeature(
            "a pie chart with several series",
            message="A pie chart draws one series. This pivot has "
            f"{len(series)}: use one value field and no column field, or another kind.",
        )

    if kind in ("column", "bar"):
        chart: Any = BarChart()
        chart.type = "col" if kind == "column" else "bar"
        chart.grouping = _GROUPING[grouping]
        if grouping != "clustered":
            chart.overlap = 100
        if gap_width is not None:
            chart.gapWidth = gap_width
    elif kind == "line":
        chart = LineChart()
        chart.grouping = "standard" if grouping == "clustered" else _GROUPING[grouping]
    else:
        chart = PieChart()
    for s in series:
        chart.series.append(s)
    for i, s in enumerate(series):
        tint = palette[i % len(palette)] if palette else None
        if tint and kind != "pie":
            s.graphicalProperties.solidFill = tint
            s.graphicalProperties.line.solidFill = tint
        if kind == "line":
            s.smooth = smooth
            s.marker = Marker(symbol="circle" if markers else "none", size=6)
            if tint and markers:
                s.marker.graphicalProperties = GraphicalProperties(solidFill=tint)
                s.marker.graphicalProperties.line.solidFill = tint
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
        for ser in series:  # Excel fills a negative bar white unless this is switched off
            if hasattr(ser, "invertIfNegative"):
                ser.invertIfNegative = False
        if gridlines:
            chart.y_axis.majorGridlines.spPr = GraphicalProperties(
                ln=LineProperties(solidFill="D9D9D9")
            )
        else:
            chart.y_axis.majorGridlines = None
        if y_format is None and grouping != "percent":
            # the axis reads the cell format without its decimals: $45,000 rather than $45,000.00
            first = next((ref for refs in info.value_fields.values() for ref in refs), "")
            if first:
                c0, r0 = range_boundaries(first)[:2]
                code: str = str(source.cell(r0, c0).number_format)
                if ".00" in code:
                    y_format = code.replace(".00", "")
        chart.y_axis.numFmt = NumFmt(formatCode=y_format or "General", sourceLinked=not y_format)
        if kind == "bar":
            # the first item on top, as in the pivot; the value axis stays at the bottom
            chart.x_axis.scaling.orientation = "maxMin"
            chart.y_axis.crosses = "max"
        if y_min is None and kind in ("column", "bar") and grouping != "percent":
            # bars are read by their length, so they start at zero unless a value is negative
            shown = [
                source.cell(r0 + i, c0).value
                for refs in info.value_fields.values()
                for ref in refs
                for c0, r0 in [range_boundaries(ref)[:2]]
                for i in range(items)
            ]
            numbers = [v for v in shown if isinstance(v, (int, float))]
            if numbers and min(numbers) >= 0:
                y_min = 0
        negative = any(
            isinstance(v, (int, float)) and v < 0
            for refs in info.value_fields.values()
            for ref in refs
            for c0, r0 in [range_boundaries(ref)[:2]]
            for v in (source.cell(r0 + i, c0).value for i in range(items))
        )
        if negative and kind in ("column", "bar", "line"):
            chart.x_axis.tickLblPos = "low"  # category names stay at the edge, off the bars
        if (
            data_labels
            and kind in ("column", "bar")
            and grouping == "clustered"
            and label_position in (None, "outside_end")
            and y_max is None
        ):
            y_min, y_max, unit = _room_for_labels(_plotted(info, source, items), y_min)
            if unit:
                chart.y_axis.majorUnit = unit
        chart.y_axis.scaling.min, chart.y_axis.scaling.max = y_min, y_max
        if x_title:
            chart.x_axis.title = x_title
            chart.x_axis.title.overlay = False
        if y_title:
            chart.y_axis.title = y_title
            chart.y_axis.title.overlay = False
        if x_label_rotation is not None:
            chart.x_axis.txPr = _text(font_size, rotation=x_label_rotation)
        elif font_size:
            chart.x_axis.txPr = _text(font_size)
        if font_size:
            chart.y_axis.txPr = _text(font_size)
    if data_labels:
        chart.dataLabels = _labels(kind, label_content, label_format, label_position, font_size)
    chart.title = title
    if chart.title is not None:
        chart.title.overlay = False
    chart.width, chart.height = width, height
    show_legend = legend if legend is not None else (len(series) > 1 or kind == "pie")
    if not show_legend:
        chart.legend = None
    else:
        chart.legend.position = _LEGEND.get(legend, "r") if isinstance(legend, str) else "r"
        chart.legend.overlay = False  # never drawn over the plot or the axis labels
        if font_size:
            chart.legend.txPr = _text(font_size)
    chart.pivotSource = PivotSource(name=f"[Book1.xlsx]{info.sheet}!{info.name}", fmtId=0)
    chart.pivotFormats = [
        PivotFormat(idx=i, marker=Marker(symbol="none")) for i in range(len(series))
    ]
    ws.add_chart(chart, anchor)
    return chart


def _plotted(info: Any, source: Any, items: int) -> list[float]:
    """The numbers the chart draws, read from the pivot cells."""
    return [
        float(v)
        for refs in info.value_fields.values()
        for ref in refs
        for c0, r0 in [range_boundaries(ref)[:2]]
        for v in (source.cell(r0 + i, c0).value for i in range(items))
        if isinstance(v, (int, float)) and not isinstance(v, bool)
    ]


def _room_for_labels(
    numbers: list[float], y_min: float | None
) -> tuple[float | None, float | None, float | None]:
    """Axis limits that leave room for the value labels outside the longest bars.

    The labels sit past the end of a bar. With the axis cut at the bar, a label on the negative
    side runs into the category names and one on the positive side into the chart's edge.
    Returns the minimum, the maximum and the major unit, or None for a limit to leave to Excel.
    """
    if not numbers:
        return y_min, None, None
    low, high = min(numbers), max(numbers)
    biggest = max(abs(low), abs(high))
    if biggest == 0:
        return y_min, None, None
    step = 10 ** math.floor(math.log10(biggest)) * 2
    unit = step if biggest / step >= 2 else step / 2
    top = math.ceil(high * 1.3 / unit) * unit if high > 0 else 0.0
    bottom = math.floor(low * 1.3 / unit) * unit if low < 0 else y_min
    return bottom, top, unit


def name_workbook(path: str, file_name: str) -> None:
    """Write the real file name into the pivot source of each chart, as Excel does.

    Charts are made with a placeholder name because the output name is not known until the
    workbook is saved. Excel rewrites the name when it opens the file, so this only makes the
    file read the way Excel's own do. A name Excel could not bracket is left as the placeholder.
    """
    import zipfile

    from xlpivot.slicers import replace_package

    if not file_name or any(ch in file_name for ch in "[]<>&\"'"):
        return
    with zipfile.ZipFile(path) as z:
        order = z.namelist()
        parts = {n: z.read(n) for n in order}
    changed = False
    for n in order:
        if n.startswith("xl/charts/chart") and b"<name>[Book1.xlsx]" in parts[n]:
            parts[n] = parts[n].replace(b"<name>[Book1.xlsx]", f"<name>[{file_name}]".encode(), 1)
            changed = True
    if changed:
        replace_package(path, order, parts)


__all__ = ["KINDS", "add_chart"]
