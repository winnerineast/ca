"""Native OOXML c:chart builder backed by embedded Excel workbooks (including Waterfall bridges)."""

from __future__ import annotations

from pptx.chart.data import CategoryChartData, XyChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION
from pptx.util import Inches, Pt

from ca.render.ooxml_utils import (
    DEFAULT_PALETTE,
    LATIN_FONT_PRIMARY,
    ConsultingPalette,
    set_ca_id,
)
from ca.schemas.slide_card import NativeChartSpec

SERIES_CYCLE_ATTRS = ("navy", "accent_blue", "positive_teal", "muted", "amber", "alert_coral")


def _compute_waterfall_series(values: list[float]) -> tuple[list[float], list[float], list[float], list[float]]:
    """Decompose waterfall steps into Base (transparent), Positive, Negative, and Total series.

    Assumes the first and last entries are totals/anchors when there are >= 3 bars;
    intermediate values are deltas.
    """
    n = len(values)
    base: list[float] = []
    pos: list[float] = []
    neg: list[float] = []
    total: list[float] = []

    running = 0.0
    for idx, val in enumerate(values):
        is_anchor = idx == 0 or (n >= 3 and idx == n - 1)
        if is_anchor:
            base.append(0.0)
            pos.append(0.0)
            neg.append(0.0)
            total.append(val)
            running = val
        elif val >= 0:
            base.append(max(0.0, running))
            pos.append(val)
            neg.append(0.0)
            total.append(0.0)
            running += val
        else:
            new_run = running + val
            base.append(max(0.0, new_run))
            pos.append(0.0)
            neg.append(abs(val))
            total.append(0.0)
            running = new_run
    return base, pos, neg, total


def render_chart(
    slide,
    spec: NativeChartSpec,
    box: tuple[float, float, float, float],
    ca_id: str,
    palette: ConsultingPalette = DEFAULT_PALETTE,
    font_name: str = LATIN_FONT_PRIMARY,
):
    """Render a native editable c:chart with embedded Excel data onto slide."""
    left, top, width, height = (Inches(v) for v in box)

    if spec.chart_type == "scatter":
        xy_data = XyChartData()
        x_vals = spec.x_values or list(range(1, (len(spec.series[0].values) + 1) if spec.series else 1))
        for s in spec.series:
            series = xy_data.add_series(s.name)
            for x, y in zip(x_vals, s.values):
                series.add_data_point(x, y)
        graphic_frame = slide.shapes.add_chart(
            XL_CHART_TYPE.XY_SCATTER,
            left,
            top,
            width,
            height,
            xy_data,
        )
        set_ca_id(graphic_frame, ca_id)
        chart = graphic_frame.chart
        _style_chart_common(chart, spec, palette, font_name)
        return graphic_frame

    chart_data = CategoryChartData()
    chart_data.categories = spec.categories or [f"Item {i + 1}" for i in range(len(spec.series[0].values) if spec.series else 0)]

    if spec.chart_type == "waterfall":
        raw_vals = spec.series[0].values if spec.series else []
        base, pos, neg, total = _compute_waterfall_series(raw_vals)
        chart_data.add_series("Base", base)
        chart_data.add_series("Increase", pos)
        chart_data.add_series("Decrease", neg)
        chart_data.add_series("Total", total)
        xl_type = XL_CHART_TYPE.COLUMN_STACKED
    else:
        for s in spec.series:
            chart_data.add_series(s.name, s.values)
        xl_map = {
            "column_clustered": XL_CHART_TYPE.COLUMN_CLUSTERED,
            "column_stacked": XL_CHART_TYPE.COLUMN_STACKED,
            "bar_clustered": XL_CHART_TYPE.BAR_CLUSTERED,
            "line": XL_CHART_TYPE.LINE_MARKERS,
        }
        xl_type = xl_map.get(spec.chart_type, XL_CHART_TYPE.COLUMN_CLUSTERED)

    graphic_frame = slide.shapes.add_chart(xl_type, left, top, width, height, chart_data)
    set_ca_id(graphic_frame, ca_id)
    chart = graphic_frame.chart
    _style_chart_common(chart, spec, palette, font_name)

    if spec.chart_type == "waterfall":
        wf_colors: list[RGBColor | None] = [
            None,  # Transparent Base
            palette.positive_teal,
            palette.alert_coral,
            palette.navy,
        ]
        for idx, series in enumerate(chart.series):
            color = wf_colors[idx] if idx < len(wf_colors) else palette.accent_blue
            if color is None:
                series.format.fill.background()
                series.format.line.fill.background()
            else:
                series.format.fill.solid()
                series.format.fill.fore_color.rgb = color
                series.format.line.fill.background()
    else:
        for idx, series in enumerate(chart.series):
            color = getattr(palette, SERIES_CYCLE_ATTRS[idx % len(SERIES_CYCLE_ATTRS)])
            if spec.chart_type == "line":
                series.format.line.color.rgb = color
                series.format.line.width = Pt(2.25)
            else:
                series.format.fill.solid()
                series.format.fill.fore_color.rgb = color
                series.format.line.fill.background()

    return graphic_frame


def _style_chart_common(
    chart,
    spec: NativeChartSpec,
    palette: ConsultingPalette,
    font_name: str,
) -> None:
    """Apply clean MBB chart styling: muted gridlines, legible labels, clear legend."""
    chart.font.name = font_name
    chart.font.size = Pt(9.5)

    if spec.title:
        chart.has_title = True
        chart.chart_title.text_frame.text = spec.title
        for p in chart.chart_title.text_frame.paragraphs:
            for r in p.runs:
                r.font.name = font_name
                r.font.size = Pt(11.5)
                r.font.bold = True
                r.font.color.rgb = palette.navy
    else:
        chart.has_title = False

    show_legend = len(chart.series) > 1 and spec.chart_type != "waterfall"
    chart.has_legend = show_legend
    if show_legend:
        chart.legend.position = XL_LEGEND_POSITION.BOTTOM
        chart.legend.include_in_layout = False
        chart.legend.font.size = Pt(9)

    try:
        val_axis = chart.value_axis
        val_axis.has_major_gridlines = True
        val_axis.major_gridlines.format.line.color.rgb = palette.border
        val_axis.major_gridlines.format.line.width = Pt(0.5)
        val_axis.tick_labels.font.size = Pt(8.5)
        val_axis.tick_labels.font.color.rgb = palette.muted
        val_axis.tick_labels.number_format = spec.number_format
        if spec.y_axis_title:
            val_axis.has_title = True
            val_axis.axis_title.text_frame.text = spec.y_axis_title
    except Exception:
        pass

    try:
        cat_axis = chart.category_axis
        cat_axis.has_major_gridlines = False
        cat_axis.tick_labels.font.size = Pt(9)
        cat_axis.tick_labels.font.color.rgb = palette.slate
        if spec.x_axis_title:
            cat_axis.has_title = True
            cat_axis.axis_title.text_frame.text = spec.x_axis_title
    except Exception:
        pass

    if spec.show_data_labels and chart.plots:
        plot = chart.plots[0]
        plot.has_data_labels = True
        dl = plot.data_labels
        dl.font.name = font_name
        dl.font.size = Pt(8.5)
        dl.font.color.rgb = palette.slate
        dl.number_format = spec.number_format
        if spec.chart_type in {"column_clustered", "bar_clustered"}:
            dl.position = XL_LABEL_POSITION.OUTSIDE_END
        elif spec.chart_type in {"column_stacked", "waterfall"}:
            dl.position = XL_LABEL_POSITION.CENTER
