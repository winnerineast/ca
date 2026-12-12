"""Native editable OOXML renderers for 14 empirical McKinsey-style consulting archetypes."""

from __future__ import annotations

from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

from ca.render.ooxml_utils import (
    DEFAULT_PALETTE,
    LATIN_FONT_PRIMARY,
    ConsultingPalette,
    disable_shadow,
    set_ca_id,
    set_shape_solid_fill,
    style_textbox,
)
from ca.schemas.slide_card import (
    BarTableSpec,
    CalculationBridgeSpec,
    CaseExampleSpec,
    DonutGridSpec,
    DumbbellSpec,
    EstimateModelSpec,
    FromToSpec,
    HarveyTableSpec,
    HeatmapSpec,
    InitiativeOnePagerSpec,
    IssueTreeNode,
    IssueTreeSpec,
    MarimekkoSpec,
    NumberedLeversSpec,
    TimelineRoadmapSpec,
)

STATUS_COLORS: dict[str, tuple[RGBColor, RGBColor]] = {
    "pass": (RGBColor(0xDC, 0xFC, 0xE7), RGBColor(0x16, 0x65, 0x34)),
    "watch": (RGBColor(0xFE, 0xF3, 0xC7), RGBColor(0x92, 0x40, 0x0E)),
    "fail": (RGBColor(0xFE, 0xE2, 0xE2), RGBColor(0x99, 0x1B, 0x1B)),
    "neutral": (RGBColor(0xF1, 0xF5, 0xF9), RGBColor(0x33, 0x41, 0x55)),
}

HEATMAP_SHADES: list[RGBColor] = [
    RGBColor(0xEC, 0xF4, 0xFA),
    RGBColor(0xBA, 0xE0, 0xF5),
    RGBColor(0x7D, 0xC4, 0xEB),
    RGBColor(0x38, 0x9E, 0xD8),
    RGBColor(0x0B, 0x5E, 0x99),
]


def _blend_rgb(c1: RGBColor, c2: RGBColor, t: float) -> RGBColor:
    return RGBColor(
        int(c1[0] + (c2[0] - c1[0]) * t),
        int(c1[1] + (c2[1] - c1[1]) * t),
        int(c1[2] + (c2[2] - c1[2]) * t),
    )


def _draw_harvey_ball(slide, cx: float, cy: float, diameter: float, rating: int, ca_id: str, palette: ConsultingPalette) -> None:
    """Draw a clean vector Harvey ball (0=empty, 1=quarter, 2=half, 3=three-quarters, 4=full)."""
    outer = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(cx), Inches(cy), Inches(diameter), Inches(diameter))
    set_shape_solid_fill(outer, palette.white if rating < 4 else palette.navy, line_color=palette.navy, line_pt=1.1)
    disable_shadow(outer)
    set_ca_id(outer, f"{ca_id}.dot")

    if rating in {1, 2, 3}:
        if rating == 2:
            inner = slide.shapes.add_shape(MSO_SHAPE.PIE, Inches(cx), Inches(cy), Inches(diameter), Inches(diameter))
            inner.adjustments[0] = -90.0
            inner.adjustments[1] = 90.0
        elif rating == 1:
            inner = slide.shapes.add_shape(MSO_SHAPE.PIE, Inches(cx), Inches(cy), Inches(diameter), Inches(diameter))
            inner.adjustments[0] = -90.0
            inner.adjustments[1] = 0.0
        else:
            inner = slide.shapes.add_shape(MSO_SHAPE.PIE, Inches(cx), Inches(cy), Inches(diameter), Inches(diameter))
            inner.adjustments[0] = -90.0
            inner.adjustments[1] = 180.0
        set_shape_solid_fill(inner, palette.navy)
        disable_shadow(inner)
        set_ca_id(inner, f"{ca_id}.dot.fill")


def render_harvey_table(
    slide,
    spec: HarveyTableSpec,
    slide_id: str,
    box: tuple[float, float, float, float],
    palette: ConsultingPalette = DEFAULT_PALETTE,
    font_name: str = LATIN_FONT_PRIMARY,
) -> None:
    """Render Harvey-ball evaluation matrix with optional metric and colored Verdict column."""
    x0, y0, w, h = box
    has_metric = bool(spec.metric_header)
    n_crit = len(spec.criteria_headers)
    n_rows = len(spec.rows)
    hdr_h = 0.46
    row_h = min(0.76, (h - hdr_h) / max(1, n_rows))

    label_w = w * 0.24
    verdict_w = w * 0.22
    metric_w = w * 0.12 if has_metric else 0.0
    crit_w = (w - label_w - verdict_w - metric_w) / max(1, n_crit)

    # Header bar
    headers: list[tuple[str, float, float, PP_ALIGN]] = [(spec.label_header if hasattr(spec, "label_header") else "Option", x0, label_w, PP_ALIGN.LEFT)]
    cur_x = x0 + label_w
    for ch in spec.criteria_headers:
        headers.append((ch, cur_x, crit_w, PP_ALIGN.CENTER))
        cur_x += crit_w
    if has_metric:
        headers.append((spec.metric_header, cur_x, metric_w, PP_ALIGN.RIGHT))
        cur_x += metric_w
    headers.append(("Verdict", cur_x, verdict_w, PP_ALIGN.LEFT))

    hdr_bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x0), Inches(y0), Inches(w), Inches(hdr_h))
    set_shape_solid_fill(hdr_bg, palette.navy)
    disable_shadow(hdr_bg)
    set_ca_id(hdr_bg, f"{slide_id}.harvey.hdr.bg")

    for c_idx, (htxt, hx, hw, align) in enumerate(headers):
        tb = slide.shapes.add_textbox(Inches(hx + 0.06), Inches(y0), Inches(hw - 0.12), Inches(hdr_h))
        set_ca_id(tb, f"{slide_id}.harvey.hdr.{c_idx}")
        style_textbox(tb, htxt, font_name=font_name, font_size_pt=10.0, bold=True, color=palette.white, align=align, anchor=MSO_ANCHOR.MIDDLE)

    # Rows
    for r_idx, row in enumerate(spec.rows):
        ry = y0 + hdr_h + r_idx * row_h
        row_bg_color = palette.card_bg if row.highlight else (palette.zebra_bg if r_idx % 2 == 1 else palette.white)
        row_border = palette.accent_blue if row.highlight else palette.border
        r_bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x0), Inches(ry), Inches(w), Inches(row_h - 0.04))
        set_shape_solid_fill(r_bg, row_bg_color, line_color=row_border, line_pt=1.5 if row.highlight else 0.5)
        disable_shadow(r_bg)
        set_ca_id(r_bg, f"{slide_id}.harvey.r{r_idx}.bg")

        ltb = slide.shapes.add_textbox(Inches(x0 + 0.08), Inches(ry), Inches(label_w - 0.14), Inches(row_h - 0.04))
        set_ca_id(ltb, f"{slide_id}.harvey.r{r_idx}.lbl")
        style_textbox(ltb, row.label, font_name=font_name, font_size_pt=10.5, bold=row.highlight or True, color=palette.navy, anchor=MSO_ANCHOR.MIDDLE)

        cur_x = x0 + label_w
        ball_d = min(0.28, (row_h - 0.12))
        for c_idx in range(n_crit):
            rating = row.ratings[c_idx] if c_idx < len(row.ratings) else 0
            bx = cur_x + (crit_w - ball_d) / 2.0
            by = ry + (row_h - 0.04 - ball_d) / 2.0
            _draw_harvey_ball(slide, bx, by, ball_d, max(0, min(4, rating)), f"{slide_id}.harvey.r{r_idx}.c{c_idx}", palette)
            cur_x += crit_w

        if has_metric:
            mtb = slide.shapes.add_textbox(Inches(cur_x + 0.04), Inches(ry), Inches(metric_w - 0.10), Inches(row_h - 0.04))
            set_ca_id(mtb, f"{slide_id}.harvey.r{r_idx}.metric")
            style_textbox(mtb, row.metric_value, font_name=font_name, font_size_pt=10.5, bold=True, color=palette.slate, align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)
            cur_x += metric_w

        chip_bg, chip_fg = STATUS_COLORS.get(row.status, STATUS_COLORS["neutral"])
        vchip = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            Inches(cur_x + 0.06),
            Inches(ry + 0.08),
            Inches(verdict_w - 0.12),
            Inches(row_h - 0.20),
        )
        set_shape_solid_fill(vchip, chip_bg)
        disable_shadow(vchip)
        set_ca_id(vchip, f"{slide_id}.harvey.r{r_idx}.verdict")
        style_textbox(vchip, row.verdict or row.status.upper(), font_name=font_name, font_size_pt=9.5, bold=True, color=chip_fg, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)


def render_heatmap(
    slide,
    spec: HeatmapSpec,
    slide_id: str,
    box: tuple[float, float, float, float],
    palette: ConsultingPalette = DEFAULT_PALETTE,
    font_name: str = LATIN_FONT_PRIMARY,
) -> None:
    """Render quantitative rank-shaded heatmap table."""
    x0, y0, w, h = box
    has_notes = any(r.verdict_note for r in spec.rows)
    n_cols = 1 + len(spec.headers) + (1 if has_notes else 0)
    n_rows = 1 + len(spec.rows)

    gf = slide.shapes.add_table(n_rows, n_cols, Inches(x0), Inches(y0), Inches(w), Inches(h))
    set_ca_id(gf, f"{slide_id}.heatmap.0")
    tbl = gf.table

    # Widths
    tbl.columns[0].width = int(Inches(w * 0.24))
    note_w = Inches(w * 0.22) if has_notes else 0
    if has_notes:
        tbl.columns[n_cols - 1].width = int(note_w)
    rem = Inches(w) - tbl.columns[0].width - (tbl.columns[n_cols - 1].width if has_notes else 0)
    for c in range(1, 1 + len(spec.headers)):
        tbl.columns[c].width = int(rem / len(spec.headers))

    # Header
    hdr_titles = ["Segment / Peer", *spec.headers] + (["Assessment"] if has_notes else [])
    for c_idx, title in enumerate(hdr_titles):
        cell = tbl.cell(0, c_idx)
        cell.fill.solid()
        cell.fill.fore_color.rgb = palette.navy
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf = cell.text_frame
        tf.clear()
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT if c_idx in {0, n_cols - 1} and has_notes else PP_ALIGN.CENTER
        r = p.add_run()
        r.text = title
        r.font.name = font_name
        r.font.size = Pt(10.0)
        r.font.bold = True
        r.font.color.rgb = palette.white

    # Compute min/max per column excluding benchmark rows
    non_bench = [r for r in spec.rows if not r.is_benchmark] or spec.rows
    col_bounds: list[tuple[float, float]] = []
    for c_idx in range(len(spec.headers)):
        vals = [r.values[c_idx] for r in non_bench if c_idx < len(r.values)]
        col_bounds.append((min(vals) if vals else 0.0, max(vals) if vals else 1.0))

    for r_idx, row in enumerate(spec.rows, start=1):
        lbl_cell = tbl.cell(r_idx, 0)
        lbl_cell.fill.solid()
        lbl_cell.fill.fore_color.rgb = palette.card_bg if (row.is_benchmark or row.highlight) else palette.white
        lbl_cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = lbl_cell.text_frame.paragraphs[0]
        run = p.add_run()
        run.text = row.label
        run.font.name = font_name
        run.font.size = Pt(10.0)
        run.font.bold = row.highlight or row.is_benchmark
        run.font.color.rgb = palette.navy if row.highlight else palette.slate

        for m_idx in range(len(spec.headers)):
            cell = tbl.cell(r_idx, m_idx + 1)
            val = row.values[m_idx] if m_idx < len(row.values) else 0.0
            disp = row.display_values[m_idx] if m_idx < len(row.display_values) else f"{val:g}"
            cell.fill.solid()
            if row.is_benchmark:
                cell.fill.fore_color.rgb = palette.zebra_bg
                txt_c = palette.slate
            else:
                lo, hi = col_bounds[m_idx]
                ratio = 0.5 if hi == lo else (val - lo) / (hi - lo)
                if m_idx in spec.low_is_better_cols:
                    ratio = 1.0 - ratio
                shade_idx = min(4, max(0, int(round(ratio * 4))))
                cell.fill.fore_color.rgb = HEATMAP_SHADES[shade_idx]
                txt_c = palette.white if shade_idx >= 3 else palette.navy

            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cp = cell.text_frame.paragraphs[0]
            cp.alignment = PP_ALIGN.CENTER
            cr = cp.add_run()
            cr.text = disp
            cr.font.name = font_name
            cr.font.size = Pt(10.0)
            cr.font.bold = row.highlight
            cr.font.color.rgb = txt_c

        if has_notes:
            ncell = tbl.cell(r_idx, n_cols - 1)
            ncell.fill.solid()
            ncell.fill.fore_color.rgb = palette.card_bg if row.highlight else palette.white
            ncell.vertical_anchor = MSO_ANCHOR.MIDDLE
            nr = ncell.text_frame.paragraphs[0].add_run()
            nr.text = row.verdict_note
            nr.font.name = font_name
            nr.font.size = Pt(9.5)
            nr.font.color.rgb = palette.slate


def render_bar_table(
    slide,
    spec: BarTableSpec,
    slide_id: str,
    box: tuple[float, float, float, float],
    palette: ConsultingPalette = DEFAULT_PALETTE,
    font_name: str = LATIN_FONT_PRIMARY,
) -> None:
    """Render rows with aligned proportional horizontal mini-bars across multiple measures."""
    x0, y0, w, h = box
    has_notes = bool(spec.note_header) or any(r.note for r in spec.rows)
    n_m = len(spec.measure_headers)
    hdr_h = 0.44
    row_h = min(0.68, (h - hdr_h) / max(1, len(spec.rows)))

    label_w = w * 0.24
    note_w = w * 0.22 if has_notes else 0.0
    m_w = (w - label_w - note_w) / max(1, n_m)

    hdr_bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x0), Inches(y0), Inches(w), Inches(hdr_h))
    set_shape_solid_fill(hdr_bg, palette.navy)
    disable_shadow(hdr_bg)
    set_ca_id(hdr_bg, f"{slide_id}.bartable.hdr.bg")

    cols_meta = [(spec.label_header, x0, label_w)]
    cx = x0 + label_w
    for mh in spec.measure_headers:
        cols_meta.append((mh, cx, m_w))
        cx += m_w
    if has_notes:
        cols_meta.append((spec.note_header or "Implication", cx, note_w))

    for idx, (htxt, hx, hw) in enumerate(cols_meta):
        tb = slide.shapes.add_textbox(Inches(hx + 0.06), Inches(y0), Inches(hw - 0.12), Inches(hdr_h))
        set_ca_id(tb, f"{slide_id}.bartable.hdr.{idx}")
        style_textbox(tb, htxt, font_name=font_name, font_size_pt=10.0, bold=True, color=palette.white, anchor=MSO_ANCHOR.MIDDLE)

    non_bench = [r for r in spec.rows if not r.is_benchmark] or spec.rows
    col_max = [max([abs(r.values[i]) for r in non_bench if i < len(r.values)] + [1e-6]) for i in range(n_m)]

    for r_idx, row in enumerate(spec.rows):
        ry = y0 + hdr_h + r_idx * row_h
        r_bg_c = palette.card_bg if row.highlight else (palette.zebra_bg if r_idx % 2 == 1 else palette.white)
        r_bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x0), Inches(ry), Inches(w), Inches(row_h - 0.04))
        set_shape_solid_fill(r_bg, r_bg_c, line_color=palette.accent_blue if row.highlight else palette.border, line_pt=1.2 if row.highlight else 0.5)
        disable_shadow(r_bg)
        set_ca_id(r_bg, f"{slide_id}.bartable.r{r_idx}.bg")

        ltb = slide.shapes.add_textbox(Inches(x0 + 0.08), Inches(ry), Inches(label_w - 0.12), Inches(row_h - 0.04))
        set_ca_id(ltb, f"{slide_id}.bartable.r{r_idx}.lbl")
        style_textbox(ltb, row.label, font_name=font_name, font_size_pt=10.0, bold=row.highlight or row.is_benchmark, color=palette.navy, anchor=MSO_ANCHOR.MIDDLE)

        cx = x0 + label_w
        bar_max_w = m_w * 0.56
        val_w = m_w * 0.36
        bar_h = min(0.24, row_h * 0.48)
        for m_idx in range(n_m):
            val = row.values[m_idx] if m_idx < len(row.values) else 0.0
            disp = row.display_values[m_idx] if m_idx < len(row.display_values) else f"{val:g}"
            frac = min(1.0, max(0.05, abs(val) / col_max[m_idx]))
            bw = bar_max_w * frac
            by = ry + (row_h - 0.04 - bar_h) / 2.0
            bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(cx + 0.06), Inches(by), Inches(bw), Inches(bar_h))
            bar_c = palette.muted if row.is_benchmark else (palette.accent_blue if row.highlight else palette.navy)
            set_shape_solid_fill(bar, bar_c)
            disable_shadow(bar)
            set_ca_id(bar, f"{slide_id}.bartable.r{r_idx}.m{m_idx}.bar")

            vtb = slide.shapes.add_textbox(Inches(cx + bar_max_w + 0.08), Inches(ry), Inches(val_w), Inches(row_h - 0.04))
            set_ca_id(vtb, f"{slide_id}.bartable.r{r_idx}.m{m_idx}.val")
            style_textbox(vtb, disp, font_name=font_name, font_size_pt=9.5, bold=row.highlight, color=palette.slate, align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)
            cx += m_w

        if has_notes:
            ntb = slide.shapes.add_textbox(Inches(cx + 0.06), Inches(ry), Inches(note_w - 0.12), Inches(row_h - 0.04))
            set_ca_id(ntb, f"{slide_id}.bartable.r{r_idx}.note")
            style_textbox(ntb, row.note, font_name=font_name, font_size_pt=9.5, color=palette.slate, anchor=MSO_ANCHOR.MIDDLE)


def render_dumbbell(
    slide,
    spec: DumbbellSpec,
    slide_id: str,
    box: tuple[float, float, float, float],
    palette: ConsultingPalette = DEFAULT_PALETTE,
    font_name: str = LATIN_FONT_PRIMARY,
) -> None:
    """Render shared-axis before/after dot-and-line gap chart sorted by magnitude."""
    x0, y0, w, h = box
    rows = list(spec.rows)
    if spec.sort_by_gap:
        rows.sort(key=lambda r: abs(r.to_val - r.from_val), reverse=True)

    all_vals = [r.from_val for r in rows] + [r.to_val for r in rows]
    vmin = min(all_vals)
    vmax = max(all_vals)
    span = max(1e-6, vmax - vmin)

    # Top legend
    hdr_h = 0.42
    leg_tb = slide.shapes.add_textbox(Inches(x0), Inches(y0), Inches(w * 0.7), Inches(hdr_h))
    set_ca_id(leg_tb, f"{slide_id}.dumbbell.legend")
    style_textbox(
        leg_tb,
        f"● {spec.series_names[0]}   ● {spec.series_names[1]}" + (f"   ({spec.unit})" if spec.unit else ""),
        font_name=font_name,
        font_size_pt=10.5,
        bold=True,
        color=palette.navy,
    )

    label_w = w * 0.24
    delta_w = w * 0.14
    plot_x = x0 + label_w + 0.2
    plot_w = w - label_w - delta_w - 0.4
    row_h = min(0.66, (h - hdr_h) / max(1, len(rows)))

    dhdr = slide.shapes.add_textbox(Inches(x0 + w - delta_w), Inches(y0), Inches(delta_w), Inches(hdr_h))
    set_ca_id(dhdr, f"{slide_id}.dumbbell.dhdr")
    style_textbox(dhdr, spec.change_header, font_name=font_name, font_size_pt=10.0, bold=True, color=palette.navy, align=PP_ALIGN.RIGHT)

    def _x_pos(val: float) -> float:
        return plot_x + ((val - vmin) / span) * plot_w

    dot_d = 0.22
    for idx, r in enumerate(rows):
        ry = y0 + hdr_h + idx * row_h
        if r.highlight:
            bg = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x0), Inches(ry), Inches(w), Inches(row_h - 0.04))
            set_shape_solid_fill(bg, palette.card_bg, line_color=palette.accent_blue, line_pt=1.0)
            disable_shadow(bg)
            set_ca_id(bg, f"{slide_id}.dumbbell.r{idx}.bg")

        ltb = slide.shapes.add_textbox(Inches(x0 + 0.08), Inches(ry), Inches(label_w), Inches(row_h - 0.04))
        set_ca_id(ltb, f"{slide_id}.dumbbell.r{idx}.lbl")
        style_textbox(ltb, r.label, font_name=font_name, font_size_pt=10.5, bold=r.highlight, color=palette.navy, anchor=MSO_ANCHOR.MIDDLE)

        x_from = _x_pos(r.from_val)
        x_to = _x_pos(r.to_val)
        cy = ry + (row_h - 0.04) / 2.0

        # Connecting bar
        line_x = min(x_from, x_to)
        line_w = max(0.06, abs(x_to - x_from))
        bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(line_x), Inches(cy - 0.025), Inches(line_w), Inches(0.05))
        set_shape_solid_fill(bar, palette.accent_blue if r.highlight else palette.border)
        disable_shadow(bar)
        set_ca_id(bar, f"{slide_id}.dumbbell.r{idx}.bar")

        # Baseline dot
        d1 = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x_from - dot_d / 2), Inches(cy - dot_d / 2), Inches(dot_d), Inches(dot_d))
        set_shape_solid_fill(d1, palette.muted)
        disable_shadow(d1)
        set_ca_id(d1, f"{slide_id}.dumbbell.r{idx}.dot0")

        # Target dot
        d2 = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x_to - dot_d / 2), Inches(cy - dot_d / 2), Inches(dot_d), Inches(dot_d))
        set_shape_solid_fill(d2, palette.accent_blue if r.highlight else palette.navy)
        disable_shadow(d2)
        set_ca_id(d2, f"{slide_id}.dumbbell.r{idx}.dot1")

        delta_txt = r.change_display or f"{r.to_val - r.from_val:+.1f}"
        dtb = slide.shapes.add_textbox(Inches(x0 + w - delta_w), Inches(ry), Inches(delta_w - 0.06), Inches(row_h - 0.04))
        set_ca_id(dtb, f"{slide_id}.dumbbell.r{idx}.delta")
        style_textbox(dtb, delta_txt, font_name=font_name, font_size_pt=10.5, bold=True, color=palette.positive_teal if r.to_val >= r.from_val else palette.alert_coral, align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)


def render_marimekko(
    slide,
    spec: MarimekkoSpec,
    slide_id: str,
    box: tuple[float, float, float, float],
    palette: ConsultingPalette = DEFAULT_PALETTE,
    font_name: str = LATIN_FONT_PRIMARY,
) -> None:
    """Render variable-width stacked Marimekko rectangles with row labels on left."""
    x0, y0, w, h = box
    has_sidebar = bool(spec.takeaway_bullets)
    chart_w = w * 0.68 if has_sidebar else w
    lbl_col_w = 1.45
    plot_x = x0 + lbl_col_w
    plot_w = chart_w - lbl_col_w
    hdr_h = 0.42
    foot_h = 0.34
    plot_y = y0 + hdr_h
    plot_h = h - hdr_h - foot_h

    total_w_val = sum(c.width_value for c in spec.columns)
    n_rows = len(spec.row_labels)
    row_colors = [
        palette.navy,
        palette.accent_blue,
        palette.positive_teal,
        palette.muted,
        palette.amber,
        palette.slate,
    ]

    # Left row labels aligned to first column vertical proportions
    first_shares = spec.columns[0].segment_shares
    first_sum = max(1e-6, sum(first_shares))
    cur_y = plot_y
    for r_idx, r_lbl in enumerate(spec.row_labels):
        sh = (first_shares[r_idx] / first_sum) * plot_h if r_idx < len(first_shares) else plot_h / max(1, n_rows)
        ltb = slide.shapes.add_textbox(Inches(x0), Inches(cur_y), Inches(lbl_col_w - 0.08), Inches(max(0.25, sh)))
        set_ca_id(ltb, f"{slide_id}.mekko.rlbl.{r_idx}")
        style_textbox(ltb, r_lbl, font_name=font_name, font_size_pt=9.5, bold=True, color=palette.navy, align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)
        cur_y += sh

    # Variable-width columns
    cur_x = plot_x
    for c_idx, col in enumerate(spec.columns):
        cw = (col.width_value / total_w_val) * plot_w
        ctb = slide.shapes.add_textbox(Inches(cur_x), Inches(y0), Inches(cw), Inches(hdr_h))
        set_ca_id(ctb, f"{slide_id}.mekko.chdr.{c_idx}")
        style_textbox(ctb, col.label, font_name=font_name, font_size_pt=9.5, bold=True, color=palette.navy, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

        sh_sum = max(1e-6, sum(col.segment_shares))
        seg_y = plot_y
        for r_idx, val in enumerate(col.segment_shares):
            sh_h = (val / sh_sum) * plot_h
            is_hi = r_idx in col.highlight_rows
            rect = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(cur_x), Inches(seg_y), Inches(cw), Inches(sh_h))
            fill_c = row_colors[r_idx % len(row_colors)]
            set_shape_solid_fill(rect, fill_c, line_color=palette.amber if is_hi else palette.white, line_pt=2.0 if is_hi else 0.75)
            disable_shadow(rect)
            set_ca_id(rect, f"{slide_id}.mekko.c{c_idx}.r{r_idx}")
            if sh_h >= 0.30 and cw >= 0.55:
                style_textbox(rect, f"{val:.0f}%", font_name=font_name, font_size_pt=9.0, bold=True, color=palette.white, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
            seg_y += sh_h
        cur_x += cw

    wtb = slide.shapes.add_textbox(Inches(plot_x), Inches(plot_y + plot_h + 0.04), Inches(plot_w), Inches(foot_h))
    set_ca_id(wtb, f"{slide_id}.mekko.width_lbl")
    style_textbox(wtb, f"Column width = {spec.width_label}", font_name=font_name, font_size_pt=9.0, italic=True, color=palette.muted, align=PP_ALIGN.CENTER)

    if has_sidebar:
        sx = x0 + chart_w + 0.24
        sw = w - chart_w - 0.24
        s_bg = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(sx), Inches(y0), Inches(sw), Inches(h))
        set_shape_solid_fill(s_bg, palette.card_bg, line_color=palette.border, line_pt=0.75)
        disable_shadow(s_bg)
        set_ca_id(s_bg, f"{slide_id}.mekko.sidebar.bg")

        stb = slide.shapes.add_textbox(Inches(sx + 0.16), Inches(y0 + 0.16), Inches(sw - 0.32), Inches(h - 0.32))
        set_ca_id(stb, f"{slide_id}.mekko.sidebar.text")
        style_textbox(stb, spec.takeaway_bullets, font_name=font_name, font_size_pt=10.5, color=palette.slate, bullet_mode=True, space_after_pt=6)


def render_donut_grid(
    slide,
    spec: DonutGridSpec,
    slide_id: str,
    box: tuple[float, float, float, float],
    palette: ConsultingPalette = DEFAULT_PALETTE,
    font_name: str = LATIN_FONT_PRIMARY,
) -> None:
    """Render 1 to 4 native OOXML doughnut share charts with center callouts and drivers."""
    x0, y0, w, h = box
    n = len(spec.items)
    gap = 0.24
    col_w = (w - gap * (n - 1)) / n
    chart_h = min(2.85, h * 0.54)

    for idx, item in enumerate(spec.items):
        cx = x0 + idx * (col_w + gap)
        ltb = slide.shapes.add_textbox(Inches(cx), Inches(y0), Inches(col_w), Inches(0.42))
        set_ca_id(ltb, f"{slide_id}.donut.{idx}.lbl")
        style_textbox(ltb, item.label, font_name=font_name, font_size_pt=12.0, bold=True, color=palette.navy, align=PP_ALIGN.CENTER)

        cdata = CategoryChartData()
        cdata.categories = [item.label, "Remaining"]
        cdata.add_series("Share", [item.share_pct, max(0.0, 100.0 - item.share_pct)])
        gf = slide.shapes.add_chart(
            XL_CHART_TYPE.DOUGHNUT,
            Inches(cx + 0.15),
            Inches(y0 + 0.44),
            Inches(col_w - 0.30),
            Inches(chart_h),
            cdata,
        )
        set_ca_id(gf, f"{slide_id}.donut.{idx}.chart")
        chart = gf.chart
        chart.has_legend = False
        chart.has_title = False
        try:
            pts = chart.series[0].points
            pts[0].format.fill.solid()
            pts[0].format.fill.fore_color.rgb = palette.accent_blue if item.emphasis else palette.navy
            pts[1].format.fill.solid()
            pts[1].format.fill.fore_color.rgb = palette.border
        except Exception:
            pass

        # Center percentage label
        ctb = slide.shapes.add_textbox(Inches(cx + col_w * 0.25), Inches(y0 + 0.44 + chart_h * 0.34), Inches(col_w * 0.50), Inches(0.65))
        set_ca_id(ctb, f"{slide_id}.donut.{idx}.center")
        style_textbox(
            ctb,
            item.center_text or f"{item.share_pct:.0f}%",
            font_name=font_name,
            font_size_pt=18.0,
            bold=True,
            color=palette.navy,
            align=PP_ALIGN.CENTER,
            anchor=MSO_ANCHOR.MIDDLE,
        )

        # Drivers box underneath
        dy = y0 + 0.52 + chart_h
        dh = max(0.8, h - (dy - y0))
        dlines = ([item.subtitle] if item.subtitle else []) + list(item.drivers)
        if dlines:
            dtb = slide.shapes.add_textbox(Inches(cx + 0.08), Inches(dy), Inches(col_w - 0.16), Inches(dh))
            set_ca_id(dtb, f"{slide_id}.donut.{idx}.drivers")
            style_textbox(dtb, dlines, font_name=font_name, font_size_pt=10.0, color=palette.slate, bullet_mode=True)


def render_from_to(
    slide,
    spec: FromToSpec,
    slide_id: str,
    box: tuple[float, float, float, float],
    palette: ConsultingPalette = DEFAULT_PALETTE,
    font_name: str = LATIN_FONT_PRIMARY,
) -> None:
    """Render structured From -> To transformation table."""
    x0, y0, w, h = box
    has_dim = any(r.dimension for r in spec.rows)
    hdr_h = 0.48
    row_h = min(0.82, (h - hdr_h) / max(1, len(spec.rows)))

    dim_w = w * 0.20 if has_dim else 0.0
    side_w = (w - dim_w - 0.50) / 2.0
    arrow_x = x0 + dim_w + side_w + 0.05

    if has_dim:
        dh = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x0), Inches(y0), Inches(dim_w - 0.06), Inches(hdr_h))
        set_shape_solid_fill(dh, palette.slate)
        disable_shadow(dh)
        set_ca_id(dh, f"{slide_id}.fromto.hdr.dim")
        style_textbox(dh, "Dimension", font_name=font_name, font_size_pt=11.0, bold=True, color=palette.white, anchor=MSO_ANCHOR.MIDDLE)

    fh = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x0 + dim_w), Inches(y0), Inches(side_w), Inches(hdr_h))
    set_shape_solid_fill(fh, palette.muted)
    disable_shadow(fh)
    set_ca_id(fh, f"{slide_id}.fromto.hdr.from")
    style_textbox(fh, spec.from_label, font_name=font_name, font_size_pt=11.5, bold=True, color=palette.white, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

    arr = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(arrow_x), Inches(y0 + 0.08), Inches(0.40), Inches(0.32))
    set_shape_solid_fill(arr, palette.accent_blue)
    disable_shadow(arr)
    set_ca_id(arr, f"{slide_id}.fromto.hdr.arrow")

    th = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x0 + dim_w + side_w + 0.50), Inches(y0), Inches(side_w), Inches(hdr_h))
    set_shape_solid_fill(th, palette.navy)
    disable_shadow(th)
    set_ca_id(th, f"{slide_id}.fromto.hdr.to")
    style_textbox(th, spec.to_label, font_name=font_name, font_size_pt=11.5, bold=True, color=palette.white, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

    for idx, r in enumerate(spec.rows):
        ry = y0 + hdr_h + 0.06 + idx * row_h
        if has_dim:
            dt = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x0), Inches(ry), Inches(dim_w - 0.06), Inches(row_h - 0.08))
            set_shape_solid_fill(dt, palette.card_bg, line_color=palette.border, line_pt=0.75)
            disable_shadow(dt)
            set_ca_id(dt, f"{slide_id}.fromto.r{idx}.dim")
            style_textbox(dt, r.dimension, font_name=font_name, font_size_pt=10.5, bold=True, color=palette.navy, anchor=MSO_ANCHOR.MIDDLE)

        fb = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x0 + dim_w), Inches(ry), Inches(side_w), Inches(row_h - 0.08))
        set_shape_solid_fill(fb, palette.zebra_bg, line_color=palette.border, line_pt=0.75)
        disable_shadow(fb)
        set_ca_id(fb, f"{slide_id}.fromto.r{idx}.from")
        style_textbox(fb, r.from_state, font_name=font_name, font_size_pt=10.5, color=palette.muted, anchor=MSO_ANCHOR.MIDDLE)

        tb = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x0 + dim_w + side_w + 0.50), Inches(ry), Inches(side_w), Inches(row_h - 0.08))
        set_shape_solid_fill(tb, palette.card_bg, line_color=palette.accent_blue, line_pt=1.2)
        disable_shadow(tb)
        set_ca_id(tb, f"{slide_id}.fromto.r{idx}.to")
        txt = f"{r.to_state}\n{r.impact_note}".strip() if r.impact_note else r.to_state
        style_textbox(tb, txt, font_name=font_name, font_size_pt=10.5, bold=True, color=palette.navy, anchor=MSO_ANCHOR.MIDDLE)


def render_issue_tree(
    slide,
    spec: IssueTreeSpec,
    slide_id: str,
    box: tuple[float, float, float, float],
    palette: ConsultingPalette = DEFAULT_PALETTE,
    font_name: str = LATIN_FONT_PRIMARY,
) -> None:
    """Render a 2-to-3 level MECE issue tree left-to-right."""
    x0, y0, w, h = box
    has_note = bool(spec.mece_note)
    tree_h = h - (0.40 if has_note else 0.0)

    def _leaf_count(node: IssueTreeNode, depth: int = 0) -> int:
        if not node.children or depth >= 2:
            return 1
        return sum(_leaf_count(ch, depth + 1) for ch in node.children)

    has_l3 = any(bool(ch.children) for ch in spec.root.children)
    cols = 3 if has_l3 else 2
    col_gap = 0.42
    col_w = (w - col_gap * (cols - 1)) / cols
    total_leaves = max(1, _leaf_count(spec.root))
    leaf_h = tree_h / total_leaves
    node_counter = 0

    def _draw_node(node: IssueTreeNode, col: int, y_start: float, y_span: float, parent_mid: tuple[float, float] | None) -> None:
        nonlocal node_counter
        nid = node_counter
        node_counter += 1
        nx = x0 + col * (col_w + col_gap)
        box_h = min(0.76, max(0.36, y_span - 0.08))
        ny = y_start + (y_span - box_h) / 2.0

        shp = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(nx), Inches(ny), Inches(col_w), Inches(box_h))
        if col == 0:
            fill_c, txt_c, b_c = palette.navy, palette.white, None
        elif node.highlight:
            fill_c, txt_c, b_c = palette.card_bg, palette.navy, palette.accent_blue
        else:
            fill_c, txt_c, b_c = palette.card_bg, palette.slate, palette.border
        set_shape_solid_fill(shp, fill_c, line_color=b_c, line_pt=1.4 if node.highlight else 0.75)
        disable_shadow(shp)
        set_ca_id(shp, f"{slide_id}.tree.n{nid}")
        label_txt = f"{node.label} ({node.value})" if node.value else node.label
        style_textbox(shp, label_txt, font_name=font_name, font_size_pt=10.0 if col < 2 else 9.5, bold=(col == 0 or node.highlight), color=txt_c, anchor=MSO_ANCHOR.MIDDLE)

        if parent_mid is not None:
            px, py = parent_mid
            cy = ny + box_h / 2.0
            conn = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(px), Inches(min(py, cy)), Inches(max(0.04, nx - px)), Inches(max(0.02, abs(cy - py))))
            # Simple horizontal bridge from mid-gap to child
            conn.left = Inches(px)
            conn.top = Inches(cy - 0.01)
            conn.width = Inches(nx - px)
            conn.height = Inches(0.02)
            set_shape_solid_fill(conn, palette.border)
            disable_shadow(conn)
            set_ca_id(conn, f"{slide_id}.tree.conn{nid}")

        if node.children and col < 2:
            cur_y = y_start
            for ch in node.children:
                cnt = _leaf_count(ch, col + 1)
                span = cnt * leaf_h
                _draw_node(ch, col + 1, cur_y, span, (nx + col_w, ny + box_h / 2.0))
                cur_y += span

    _draw_node(spec.root, 0, y0, tree_h, None)

    if has_note:
        ntb = slide.shapes.add_textbox(Inches(x0), Inches(y0 + tree_h + 0.06), Inches(w), Inches(0.32))
        set_ca_id(ntb, f"{slide_id}.tree.mece_note")
        style_textbox(ntb, spec.mece_note, font_name=font_name, font_size_pt=9.5, italic=True, color=palette.muted)


def render_calculation_bridge(
    slide,
    spec: CalculationBridgeSpec,
    slide_id: str,
    box: tuple[float, float, float, float],
    palette: ConsultingPalette = DEFAULT_PALETTE,
    font_name: str = LATIN_FONT_PRIMARY,
) -> None:
    """Render equation cards (A x B - C = Result) + assumptions block."""
    x0, y0, w, h = box
    has_assump = bool(spec.assumptions)
    eq_h = h * 0.48 if has_assump else h * 0.72
    n = len(spec.terms)
    op_w = 0.34
    card_w = (w - op_w * max(0, n - 1)) / max(1, n)

    cx = x0
    for idx, term in enumerate(spec.terms):
        if idx > 0:
            op_tb = slide.shapes.add_textbox(Inches(cx), Inches(y0), Inches(op_w), Inches(eq_h))
            set_ca_id(op_tb, f"{slide_id}.calc.op.{idx}")
            style_textbox(op_tb, term.op or "=", font_name=font_name, font_size_pt=20.0, bold=True, color=palette.navy, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
            cx += op_w

        card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(cx), Inches(y0), Inches(card_w), Inches(eq_h))
        fill_c = palette.navy if term.is_result else palette.card_bg
        txt_c = palette.white if term.is_result else palette.navy
        set_shape_solid_fill(card, fill_c, line_color=None if term.is_result else palette.border, line_pt=1.0)
        disable_shadow(card)
        set_ca_id(card, f"{slide_id}.calc.term.{idx}")
        style_textbox(
            card,
            [term.label.upper(), term.value],
            font_name=font_name,
            font_size_pt=14.0 if term.is_result else 13.0,
            bold=True,
            color=txt_c,
            align=PP_ALIGN.CENTER,
            anchor=MSO_ANCHOR.MIDDLE,
            space_after_pt=8,
        )
        cx += card_w

    if has_assump:
        ay = y0 + eq_h + 0.24
        ah = h - eq_h - 0.24
        abg = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x0), Inches(ay), Inches(w), Inches(ah))
        set_shape_solid_fill(abg, palette.zebra_bg, line_color=palette.border, line_pt=0.75)
        disable_shadow(abg)
        set_ca_id(abg, f"{slide_id}.calc.assump.bg")

        ahdr = slide.shapes.add_textbox(Inches(x0 + 0.16), Inches(ay + 0.10), Inches(w - 0.32), Inches(0.32))
        set_ca_id(ahdr, f"{slide_id}.calc.assump.hdr")
        style_textbox(ahdr, spec.assumptions_header, font_name=font_name, font_size_pt=11.0, bold=True, color=palette.navy)

        atb = slide.shapes.add_textbox(Inches(x0 + 0.16), Inches(ay + 0.44), Inches(w - 0.32), Inches(ah - 0.52))
        set_ca_id(atb, f"{slide_id}.calc.assump.text")
        style_textbox(atb, spec.assumptions, font_name=font_name, font_size_pt=10.5, color=palette.slate, bullet_mode=True)


def render_estimate_model(
    slide,
    spec: EstimateModelSpec,
    slide_id: str,
    box: tuple[float, float, float, float],
    palette: ConsultingPalette = DEFAULT_PALETTE,
    font_name: str = LATIN_FONT_PRIMARY,
) -> None:
    """Render left driver table paired with right horizontal sensitivity tornado."""
    x0, y0, w, h = box
    drivers = sorted(spec.drivers, key=lambda d: abs(d.high_impact - d.low_impact), reverse=True)
    left_w = w * 0.48
    right_x = x0 + left_w + 0.24
    right_w = w - left_w - 0.24

    # Left native driver table
    gf = slide.shapes.add_table(len(drivers) + 2, 4, Inches(x0), Inches(y0), Inches(left_w), Inches(h))
    set_ca_id(gf, f"{slide_id}.model.table")
    tbl = gf.table
    for c_idx, frac in enumerate((0.36, 0.20, 0.24, 0.20)):
        tbl.columns[c_idx].width = int(Inches(left_w * frac))

    for c_idx, htxt in enumerate(("Driver", "Base", "Basis", "Range")):
        cell = tbl.cell(0, c_idx)
        cell.fill.solid()
        cell.fill.fore_color.rgb = palette.navy
        r = cell.text_frame.paragraphs[0].add_run()
        r.text = htxt
        r.font.name = font_name
        r.font.size = Pt(9.5)
        r.font.bold = True
        r.font.color.rgb = palette.white

    for idx, d in enumerate(drivers, start=1):
        vals = [d.label, d.base_display, d.basis, f"{d.low_impact:g} to {d.high_impact:g}"]
        for c_idx, txt in enumerate(vals):
            cell = tbl.cell(idx, c_idx)
            cell.fill.solid()
            cell.fill.fore_color.rgb = palette.zebra_bg if idx % 2 == 0 else palette.white
            r = cell.text_frame.paragraphs[0].add_run()
            r.text = txt
            r.font.name = font_name
            r.font.size = Pt(9.0)
            r.font.color.rgb = palette.slate

    res_row = len(drivers) + 1
    for c_idx, txt in enumerate((spec.result_label, f"{spec.base_value:g} {spec.unit}".strip(), "Baseline", "")):
        cell = tbl.cell(res_row, c_idx)
        cell.fill.solid()
        cell.fill.fore_color.rgb = palette.card_bg
        r = cell.text_frame.paragraphs[0].add_run()
        r.text = txt
        r.font.name = font_name
        r.font.size = Pt(9.5)
        r.font.bold = True
        r.font.color.rgb = palette.navy

    # Right Tornado native clustered bar chart (sorted widest swing on top -> reverse order for bar chart)
    rev = list(reversed(drivers))
    cdata = CategoryChartData()
    cdata.categories = [d.label for d in rev]
    cdata.add_series("Downside (Low)", [d.low_impact - spec.base_value for d in rev])
    cdata.add_series("Upside (High)", [d.high_impact - spec.base_value for d in rev])
    cgf = slide.shapes.add_chart(
        XL_CHART_TYPE.BAR_CLUSTERED,
        Inches(right_x),
        Inches(y0),
        Inches(right_w),
        Inches(h),
        cdata,
    )
    set_ca_id(cgf, f"{slide_id}.model.tornado")
    chart = cgf.chart
    chart.has_title = True
    chart.chart_title.text_frame.text = f"Sensitivity vs. {spec.result_label} ({spec.base_value:g})"
    chart.series[0].format.fill.solid()
    chart.series[0].format.fill.fore_color.rgb = palette.alert_coral
    chart.series[1].format.fill.solid()
    chart.series[1].format.fill.fore_color.rgb = palette.positive_teal
    if chart.plots:
        chart.plots[0].has_data_labels = True
        chart.plots[0].data_labels.position = XL_LABEL_POSITION.OUTSIDE_END


def render_numbered_levers(
    slide,
    spec: NumberedLeversSpec,
    slide_id: str,
    box: tuple[float, float, float, float],
    palette: ConsultingPalette = DEFAULT_PALETTE,
    font_name: str = LATIN_FONT_PRIMARY,
) -> None:
    """Render coded strategic levers list with quantified impact and total bar."""
    x0, y0, w, h = box
    has_total = bool(spec.total_value)
    hdr_h = 0.42
    tot_h = 0.56 if has_total else 0.0
    row_h = min(0.78, (h - hdr_h - tot_h - 0.12) / max(1, len(spec.items)))

    hdr = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x0), Inches(y0), Inches(w), Inches(hdr_h))
    set_shape_solid_fill(hdr, palette.navy)
    disable_shadow(hdr)
    set_ca_id(hdr, f"{slide_id}.levers.hdr.bg")

    w0, w1, w2 = w * 0.12, w * 0.66, w * 0.22
    for idx, (txt, hx, hw, align) in enumerate(
        [(spec.headers[0], x0, w0, PP_ALIGN.CENTER), (spec.headers[1], x0 + w0, w1, PP_ALIGN.LEFT), (spec.headers[2], x0 + w0 + w1, w2, PP_ALIGN.RIGHT)]
    ):
        tb = slide.shapes.add_textbox(Inches(hx + 0.06), Inches(y0), Inches(hw - 0.12), Inches(hdr_h))
        set_ca_id(tb, f"{slide_id}.levers.hdr.{idx}")
        style_textbox(tb, txt, font_name=font_name, font_size_pt=10.5, bold=True, color=palette.white, align=align, anchor=MSO_ANCHOR.MIDDLE)

    for idx, item in enumerate(spec.items):
        ry = y0 + hdr_h + idx * row_h
        rbg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x0), Inches(ry), Inches(w), Inches(row_h - 0.05))
        set_shape_solid_fill(rbg, palette.zebra_bg if idx % 2 == 1 else palette.white, line_color=palette.border, line_pt=0.6)
        disable_shadow(rbg)
        set_ca_id(rbg, f"{slide_id}.levers.r{idx}.bg")

        badge = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x0 + 0.12), Inches(ry + 0.08), Inches(w0 - 0.24), Inches(row_h - 0.20))
        set_shape_solid_fill(badge, palette.accent_blue)
        disable_shadow(badge)
        set_ca_id(badge, f"{slide_id}.levers.r{idx}.code")
        style_textbox(badge, item.code, font_name=font_name, font_size_pt=10.5, bold=True, color=palette.white, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

        desc = f"{item.title} — {item.description}" if item.description else item.title
        dtb = slide.shapes.add_textbox(Inches(x0 + w0 + 0.08), Inches(ry), Inches(w1 - 0.16), Inches(row_h - 0.05))
        set_ca_id(dtb, f"{slide_id}.levers.r{idx}.text")
        style_textbox(dtb, desc, font_name=font_name, font_size_pt=10.5, color=palette.slate, anchor=MSO_ANCHOR.MIDDLE)

        itb = slide.shapes.add_textbox(Inches(x0 + w0 + w1), Inches(ry), Inches(w2 - 0.10), Inches(row_h - 0.05))
        set_ca_id(itb, f"{slide_id}.levers.r{idx}.impact")
        style_textbox(itb, item.impact, font_name=font_name, font_size_pt=11.0, bold=True, color=palette.navy, align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)

    if has_total:
        ty = y0 + hdr_h + len(spec.items) * row_h + 0.06
        tot_bg = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x0), Inches(ty), Inches(w), Inches(tot_h))
        set_shape_solid_fill(tot_bg, palette.navy)
        disable_shadow(tot_bg)
        set_ca_id(tot_bg, f"{slide_id}.levers.total.bg")

        ttb = slide.shapes.add_textbox(Inches(x0 + 0.16), Inches(ty), Inches(w * 0.70), Inches(tot_h))
        set_ca_id(ttb, f"{slide_id}.levers.total.lbl")
        style_textbox(ttb, spec.total_label, font_name=font_name, font_size_pt=11.5, bold=True, color=palette.white, anchor=MSO_ANCHOR.MIDDLE)

        vtb = slide.shapes.add_textbox(Inches(x0 + w * 0.70), Inches(ty), Inches(w * 0.30 - 0.14), Inches(tot_h))
        set_ca_id(vtb, f"{slide_id}.levers.total.val")
        style_textbox(vtb, spec.total_value, font_name=font_name, font_size_pt=12.5, bold=True, color=palette.white, align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)


def render_case_example(
    slide,
    spec: CaseExampleSpec,
    slide_id: str,
    box: tuple[float, float, float, float],
    palette: ConsultingPalette = DEFAULT_PALETTE,
    font_name: str = LATIN_FONT_PRIMARY,
) -> None:
    """Render 3-column Situation / Approach / Impact case study."""
    x0, y0, w, h = box
    sub_h = 0.46
    stb = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x0), Inches(y0), Inches(w), Inches(sub_h))
    set_shape_solid_fill(stb, palette.card_bg, line_color=palette.border, line_pt=0.75)
    disable_shadow(stb)
    set_ca_id(stb, f"{slide_id}.case.subject")
    style_textbox(stb, f"Case Subject: {spec.subject}", font_name=font_name, font_size_pt=11.5, bold=True, color=palette.navy, anchor=MSO_ANCHOR.MIDDLE, margin_lr_in=0.14)

    gap = 0.24
    col_w = (w - gap * 2) / 3.0
    cy = y0 + sub_h + 0.16
    ch = h - sub_h - 0.16
    cols = [("Situation", spec.situation, palette.slate), ("Approach", spec.approach, palette.accent_blue), ("Impact", spec.impact, palette.navy)]

    for idx, (title, bullets, hdr_c) in enumerate(cols):
        cx = x0 + idx * (col_w + gap)
        bg = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(cx), Inches(cy), Inches(col_w), Inches(ch))
        set_shape_solid_fill(bg, palette.card_bg if idx == 2 else palette.zebra_bg, line_color=palette.accent_blue if idx == 2 else palette.border, line_pt=1.2 if idx == 2 else 0.75)
        disable_shadow(bg)
        set_ca_id(bg, f"{slide_id}.case.c{idx}.bg")

        hdr = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(cx), Inches(cy), Inches(col_w), Inches(0.42))
        set_shape_solid_fill(hdr, hdr_c)
        disable_shadow(hdr)
        set_ca_id(hdr, f"{slide_id}.case.c{idx}.hdr")
        style_textbox(hdr, title, font_name=font_name, font_size_pt=11.0, bold=True, color=palette.white, anchor=MSO_ANCHOR.MIDDLE, margin_lr_in=0.14)

        tb = slide.shapes.add_textbox(Inches(cx + 0.14), Inches(cy + 0.52), Inches(col_w - 0.28), Inches(ch - 0.62))
        set_ca_id(tb, f"{slide_id}.case.c{idx}.text")
        style_textbox(tb, bullets, font_name=font_name, font_size_pt=11.0 if idx < 2 else 12.0, bold=(idx == 2), color=palette.navy if idx == 2 else palette.slate, bullet_mode=True, space_after_pt=6)


def render_timeline_roadmap(
    slide,
    spec: TimelineRoadmapSpec,
    slide_id: str,
    box: tuple[float, float, float, float],
    palette: ConsultingPalette = DEFAULT_PALETTE,
    font_name: str = LATIN_FONT_PRIMARY,
) -> None:
    """Render Gantt-style execution timeline across discrete periods."""
    x0, y0, w, h = box
    n_p = len(spec.periods)
    lbl_w = w * 0.24
    grid_x = x0 + lbl_w
    grid_w = w - lbl_w
    p_w = grid_w / max(1, n_p)
    hdr_h = 0.44
    row_h = min(0.70, (h - hdr_h) / max(1, len(spec.bars)))

    hdr_l = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x0), Inches(y0), Inches(lbl_w), Inches(hdr_h))
    set_shape_solid_fill(hdr_l, palette.navy)
    disable_shadow(hdr_l)
    set_ca_id(hdr_l, f"{slide_id}.gantt.hdr.lbl")
    style_textbox(hdr_l, "Workstream", font_name=font_name, font_size_pt=10.5, bold=True, color=palette.white, anchor=MSO_ANCHOR.MIDDLE)

    for p_idx, p_name in enumerate(spec.periods):
        px = grid_x + p_idx * p_w
        ph = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(px), Inches(y0), Inches(p_w), Inches(hdr_h))
        set_shape_solid_fill(ph, palette.navy if p_idx % 2 == 0 else palette.slate, line_color=palette.white, line_pt=0.5)
        disable_shadow(ph)
        set_ca_id(ph, f"{slide_id}.gantt.hdr.{p_idx}")
        style_textbox(ph, p_name, font_name=font_name, font_size_pt=10.0, bold=True, color=palette.white, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

    for idx, bar in enumerate(spec.bars):
        ry = y0 + hdr_h + idx * row_h
        rbg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x0), Inches(ry), Inches(w), Inches(row_h - 0.04))
        set_shape_solid_fill(rbg, palette.zebra_bg if idx % 2 == 1 else palette.white, line_color=palette.border, line_pt=0.5)
        disable_shadow(rbg)
        set_ca_id(rbg, f"{slide_id}.gantt.r{idx}.bg")

        ltb = slide.shapes.add_textbox(Inches(x0 + 0.08), Inches(ry), Inches(lbl_w - 0.14), Inches(row_h - 0.04))
        set_ca_id(ltb, f"{slide_id}.gantt.r{idx}.lbl")
        style_textbox(ltb, bar.workstream, font_name=font_name, font_size_pt=10.5, bold=True, color=palette.navy, anchor=MSO_ANCHOR.MIDDLE)

        s_idx = max(0, min(n_p - 1, bar.start_period))
        e_idx = max(s_idx, min(n_p - 1, bar.end_period))
        bx = grid_x + s_idx * p_w + 0.06
        bw = (e_idx - s_idx + 1) * p_w - 0.12
        bh = min(0.42, row_h - 0.16)
        by = ry + (row_h - 0.04 - bh) / 2.0

        bshp = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(bx), Inches(by), Inches(bw), Inches(bh))
        set_shape_solid_fill(bshp, palette.accent_blue if bar.emphasis else palette.navy)
        disable_shadow(bshp)
        set_ca_id(bshp, f"{slide_id}.gantt.r{idx}.bar")
        style_textbox(bshp, bar.label, font_name=font_name, font_size_pt=9.5, bold=True, color=palette.white, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

        if bar.milestone_period is not None:
            m_idx = max(0, min(n_p - 1, bar.milestone_period))
            mx = grid_x + (m_idx + 0.5) * p_w - 0.11
            my = ry + (row_h - 0.04) / 2.0 - 0.11
            diam = slide.shapes.add_shape(MSO_SHAPE.DIAMOND, Inches(mx), Inches(my), Inches(0.22), Inches(0.22))
            set_shape_solid_fill(diam, palette.amber, line_color=palette.white, line_pt=1.0)
            disable_shadow(diam)
            set_ca_id(diam, f"{slide_id}.gantt.r{idx}.dot")


def render_initiative_one_pager(
    slide,
    spec: InitiativeOnePagerSpec,
    slide_id: str,
    box: tuple[float, float, float, float],
    palette: ConsultingPalette = DEFAULT_PALETTE,
    font_name: str = LATIN_FONT_PRIMARY,
) -> None:
    """Render initiative charter with Aim + Impact pill banner and action-owner table."""
    x0, y0, w, h = box
    ban_h = 0.62
    aim_w = w * 0.72
    pill_w = w - aim_w - 0.16

    ab = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x0), Inches(y0), Inches(aim_w), Inches(ban_h))
    set_shape_solid_fill(ab, palette.card_bg, line_color=palette.border, line_pt=0.75)
    disable_shadow(ab)
    set_ca_id(ab, f"{slide_id}.init.aim")
    style_textbox(ab, f"Aim: {spec.aim}", font_name=font_name, font_size_pt=11.0, bold=True, color=palette.navy, anchor=MSO_ANCHOR.MIDDLE, margin_lr_in=0.14)

    pb = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x0 + aim_w + 0.16), Inches(y0), Inches(pill_w), Inches(ban_h))
    set_shape_solid_fill(pb, palette.navy)
    disable_shadow(pb)
    set_ca_id(pb, f"{slide_id}.init.pill")
    style_textbox(pb, spec.headline_impact, font_name=font_name, font_size_pt=11.5, bold=True, color=palette.white, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

    ty = y0 + ban_h + 0.16
    th = h - ban_h - 0.16
    gf = slide.shapes.add_table(len(spec.rows) + 1, 5, Inches(x0), Inches(ty), Inches(w), Inches(th))
    set_ca_id(gf, f"{slide_id}.init.table")
    tbl = gf.table
    for c_idx, frac in enumerate((0.18, 0.40, 0.16, 0.14, 0.12)):
        tbl.columns[c_idx].width = int(Inches(w * frac))

    for c_idx, htxt in enumerate(("Workstream", "Key Actions", "Impact", "Owner", "Timing")):
        cell = tbl.cell(0, c_idx)
        cell.fill.solid()
        cell.fill.fore_color.rgb = palette.navy
        r = cell.text_frame.paragraphs[0].add_run()
        r.text = htxt
        r.font.name = font_name
        r.font.size = Pt(10.0)
        r.font.bold = True
        r.font.color.rgb = palette.white

    for idx, row in enumerate(spec.rows, start=1):
        vals = [row.workstream, row.key_actions, row.impact, row.owner, row.timing]
        for c_idx, txt in enumerate(vals):
            cell = tbl.cell(idx, c_idx)
            cell.fill.solid()
            cell.fill.fore_color.rgb = palette.zebra_bg if idx % 2 == 0 else palette.white
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            r = cell.text_frame.paragraphs[0].add_run()
            r.text = txt
            r.font.name = font_name
            r.font.size = Pt(9.5)
            r.font.bold = c_idx in {0, 2}
            r.font.color.rgb = palette.navy if c_idx == 2 else palette.slate
