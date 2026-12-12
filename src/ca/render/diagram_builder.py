"""Native editable OOXML consulting diagrams, KPI grids, and visual card builders."""

from __future__ import annotations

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
    FrameworkDiagramSpec,
    KPIGridSpec,
    ProcessFlowSpec,
    TextCardsSpec,
    TwoColumnSpec,
)


def render_kpi_grid(
    slide,
    spec: KPIGridSpec,
    slide_id: str,
    box: tuple[float, float, float, float],
    palette: ConsultingPalette = DEFAULT_PALETTE,
    font_name: str = LATIN_FONT_PRIMARY,
) -> None:
    """Render KPI hero tiles plus optional synthesis takeaway bar."""
    x0, y0, w, h = box
    has_synth = bool(spec.synthesis_bullets)
    grid_h = h * 0.62 if has_synth else h
    n = len(spec.metrics)
    cols = min(4, max(1, n))
    rows = 1 if n <= 4 else 2
    gap = 0.22
    card_w = (w - gap * (cols - 1)) / cols
    card_h = (grid_h - gap * (rows - 1)) / rows

    for idx, metric in enumerate(spec.metrics):
        r = idx // cols
        c = idx % cols
        cx = x0 + c * (card_w + gap)
        cy = y0 + r * (card_h + gap)

        card_bg = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            Inches(cx),
            Inches(cy),
            Inches(card_w),
            Inches(card_h),
        )
        set_shape_solid_fill(card_bg, palette.card_bg, line_color=palette.border, line_pt=0.75)
        disable_shadow(card_bg)
        set_ca_id(card_bg, f"{slide_id}.kpi.{idx}.bg")

        # Top accent bar
        bar = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE,
            Inches(cx),
            Inches(cy),
            Inches(card_w),
            Inches(0.06),
        )
        bar_color = (
            palette.positive_teal
            if metric.is_positive is True
            else (palette.alert_coral if metric.is_positive is False else palette.accent_blue)
        )
        set_shape_solid_fill(bar, bar_color)
        disable_shadow(bar)
        set_ca_id(bar, f"{slide_id}.kpi.{idx}.accent")

        tb = slide.shapes.add_textbox(
            Inches(cx + 0.16),
            Inches(cy + 0.14),
            Inches(card_w - 0.32),
            Inches(card_h - 0.24),
        )
        set_ca_id(tb, f"{slide_id}.kpi.{idx}.text")
        tf = tb.text_frame
        tf.clear()
        tf.word_wrap = True

        p_label = tf.paragraphs[0]
        p_label.space_after = Pt(4)
        r_lbl = p_label.add_run()
        r_lbl.text = metric.label.upper()
        r_lbl.font.name = font_name
        r_lbl.font.size = Pt(9.5)
        r_lbl.font.bold = True
        r_lbl.font.color.rgb = palette.muted

        p_val = tf.add_paragraph()
        p_val.space_after = Pt(3)
        r_val = p_val.add_run()
        r_val.text = metric.value
        r_val.font.name = font_name
        r_val.font.size = Pt(24 if rows == 1 else 20)
        r_val.font.bold = True
        r_val.font.color.rgb = palette.navy

        if metric.delta:
            p_delta = tf.add_paragraph()
            p_delta.space_after = Pt(2)
            r_d = p_delta.add_run()
            r_d.text = metric.delta
            r_d.font.name = font_name
            r_d.font.size = Pt(10.5)
            r_d.font.bold = True
            r_d.font.color.rgb = bar_color

        if metric.context:
            p_ctx = tf.add_paragraph()
            r_c = p_ctx.add_run()
            r_c.text = metric.context
            r_c.font.name = font_name
            r_c.font.size = Pt(9.5)
            r_c.font.color.rgb = palette.slate

    if has_synth:
        sy = y0 + grid_h + 0.22
        sh = h - grid_h - 0.22
        synth_bg = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            Inches(x0),
            Inches(sy),
            Inches(w),
            Inches(sh),
        )
        set_shape_solid_fill(synth_bg, palette.white, line_color=palette.navy, line_pt=1.0)
        disable_shadow(synth_bg)
        set_ca_id(synth_bg, f"{slide_id}.kpi.synthesis.bg")

        stb = slide.shapes.add_textbox(Inches(x0 + 0.2), Inches(sy + 0.12), Inches(w - 0.4), Inches(sh - 0.24))
        set_ca_id(stb, f"{slide_id}.kpi.synthesis.text")
        style_textbox(
            stb,
            spec.synthesis_bullets,
            font_name=font_name,
            font_size_pt=11.0,
            color=palette.slate,
            bullet_mode=True,
        )


def render_framework_diagram(
    slide,
    spec: FrameworkDiagramSpec,
    slide_id: str,
    box: tuple[float, float, float, float],
    palette: ConsultingPalette = DEFAULT_PALETTE,
    font_name: str = LATIN_FONT_PRIMARY,
) -> None:
    """Render 2x2 matrix, pyramid, timeline, or value chain using native OOXML shapes."""
    x0, y0, w, h = box
    nodes = spec.nodes

    if spec.diagram_type == "matrix_2x2":
        pad_l = 0.55 if spec.y_axis_label else 0.0
        pad_b = 0.40 if spec.x_axis_label else 0.0
        gx, gy = x0 + pad_l, y0
        gw, gh = w - pad_l, h - pad_b
        gap = 0.18
        cell_w = (gw - gap) / 2.0
        cell_h = (gh - gap) / 2.0

        if spec.y_axis_label:
            y_lbl = slide.shapes.add_textbox(Inches(x0), Inches(gy + gh * 0.35), Inches(0.50), Inches(1.2))
            set_ca_id(y_lbl, f"{slide_id}.matrix.y_axis")
            style_textbox(y_lbl, spec.y_axis_label, font_name=font_name, font_size_pt=10, bold=True, color=palette.navy, align=PP_ALIGN.CENTER)

        if spec.x_axis_label:
            x_lbl = slide.shapes.add_textbox(Inches(gx), Inches(gy + gh + 0.06), Inches(gw), Inches(0.32))
            set_ca_id(x_lbl, f"{slide_id}.matrix.x_axis")
            style_textbox(x_lbl, spec.x_axis_label, font_name=font_name, font_size_pt=10, bold=True, color=palette.navy, align=PP_ALIGN.CENTER)

        for idx, node in enumerate(nodes[:4]):
            r = idx // 2
            c = idx % 2
            nx = gx + c * (cell_w + gap)
            ny = gy + r * (cell_h + gap)
            quad = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(nx), Inches(ny), Inches(cell_w), Inches(cell_h))
            fill_c = palette.card_bg if idx != 1 else palette.white
            border_c = palette.accent_blue if idx == 1 else palette.border
            set_shape_solid_fill(quad, fill_c, line_color=border_c, line_pt=1.5 if idx == 1 else 0.75)
            disable_shadow(quad)
            set_ca_id(quad, f"{slide_id}.matrix.q{idx}.bg")

            qtb = slide.shapes.add_textbox(Inches(nx + 0.18), Inches(ny + 0.14), Inches(cell_w - 0.36), Inches(cell_h - 0.28))
            set_ca_id(qtb, f"{slide_id}.matrix.q{idx}.text")
            lines = [node.title] + ([node.body] if node.body else [])
            tf = qtb.text_frame
            tf.clear()
            tf.word_wrap = True
            p0 = tf.paragraphs[0]
            p0.space_after = Pt(6)
            r0 = p0.add_run()
            r0.text = f"{node.tag + ' — ' if node.tag else ''}{node.title}"
            r0.font.name = font_name
            r0.font.size = Pt(12.5)
            r0.font.bold = True
            r0.font.color.rgb = palette.navy
            if len(lines) > 1:
                p1 = tf.add_paragraph()
                r1 = p1.add_run()
                r1.text = node.body
                r1.font.name = font_name
                r1.font.size = Pt(10.5)
                r1.font.color.rgb = palette.slate
        return

    if spec.diagram_type == "pyramid":
        n = min(5, len(nodes))
        gap = 0.12
        tier_h = (h - gap * (n - 1)) / n
        for idx, node in enumerate(nodes[:n]):
            frac = 0.42 + (0.58 * (idx / max(1, n - 1)))
            tw = w * frac
            tx = x0 + (w - tw) / 2.0
            ty = y0 + idx * (tier_h + gap)
            tier = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(tx), Inches(ty), Inches(tw), Inches(tier_h))
            fill_c = palette.navy if idx == 0 else (palette.accent_blue if idx == 1 else palette.card_bg)
            txt_c = palette.white if idx < 2 else palette.navy
            set_shape_solid_fill(tier, fill_c, line_color=palette.border if idx >= 2 else None)
            disable_shadow(tier)
            set_ca_id(tier, f"{slide_id}.pyramid.{idx}.bg")
            style_textbox(
                tier,
                f"{node.title}: {node.body}" if node.body else node.title,
                font_name=font_name,
                font_size_pt=11.0,
                bold=True,
                color=txt_c,
                align=PP_ALIGN.CENTER,
                anchor=MSO_ANCHOR.MIDDLE,
            )
        return

    # timeline or value_chain (horizontal blocks + descriptions below)
    n = min(6, len(nodes))
    gap = 0.16
    col_w = (w - gap * (n - 1)) / n
    head_h = 0.72
    for idx, node in enumerate(nodes[:n]):
        cx = x0 + idx * (col_w + gap)
        shp_type = MSO_SHAPE.CHEVRON if spec.diagram_type == "value_chain" else MSO_SHAPE.ROUNDED_RECTANGLE
        hdr = slide.shapes.add_shape(shp_type, Inches(cx), Inches(y0), Inches(col_w), Inches(head_h))
        set_shape_solid_fill(hdr, palette.navy if idx % 2 == 0 else palette.accent_blue)
        disable_shadow(hdr)
        set_ca_id(hdr, f"{slide_id}.flow.{idx}.hdr")
        style_textbox(
            hdr,
            node.tag or node.title,
            font_name=font_name,
            font_size_pt=10.5,
            bold=True,
            color=palette.white,
            align=PP_ALIGN.CENTER,
            anchor=MSO_ANCHOR.MIDDLE,
        )

        body_bg = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            Inches(cx),
            Inches(y0 + head_h + 0.12),
            Inches(col_w),
            Inches(h - head_h - 0.12),
        )
        set_shape_solid_fill(body_bg, palette.card_bg, line_color=palette.border, line_pt=0.75)
        disable_shadow(body_bg)
        set_ca_id(body_bg, f"{slide_id}.flow.{idx}.bg")

        btb = slide.shapes.add_textbox(
            Inches(cx + 0.12),
            Inches(y0 + head_h + 0.22),
            Inches(col_w - 0.24),
            Inches(h - head_h - 0.34),
        )
        set_ca_id(btb, f"{slide_id}.flow.{idx}.text")
        lines = [node.title] if node.tag else []
        if node.body:
            lines.append(node.body)
        style_textbox(btb, lines or [node.title], font_name=font_name, font_size_pt=10.5, color=palette.slate)


def render_process_flow(
    slide,
    spec: ProcessFlowSpec,
    slide_id: str,
    box: tuple[float, float, float, float],
    palette: ConsultingPalette = DEFAULT_PALETTE,
    font_name: str = LATIN_FONT_PRIMARY,
) -> None:
    """Render chevron workflow with optional bottom callout banner."""
    x0, y0, w, h = box
    has_callout = bool(spec.bottom_callout)
    flow_h = h - 0.95 if has_callout else h
    as_framework = FrameworkDiagramSpec(diagram_type="value_chain", nodes=spec.steps)
    render_framework_diagram(slide, as_framework, slide_id, (x0, y0, w, flow_h), palette, font_name)

    if has_callout:
        cy = y0 + flow_h + 0.18
        banner = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x0), Inches(cy), Inches(w), Inches(0.75))
        set_shape_solid_fill(banner, palette.navy)
        disable_shadow(banner)
        set_ca_id(banner, f"{slide_id}.process.callout")
        style_textbox(
            banner,
            spec.bottom_callout,
            font_name=font_name,
            font_size_pt=11.0,
            bold=True,
            color=palette.white,
            anchor=MSO_ANCHOR.MIDDLE,
            margin_lr_in=0.20,
        )


def render_two_column(
    slide,
    spec: TwoColumnSpec,
    slide_id: str,
    box: tuple[float, float, float, float],
    palette: ConsultingPalette = DEFAULT_PALETTE,
    font_name: str = LATIN_FONT_PRIMARY,
) -> None:
    """Render structured two-column comparison with optional bottom takeaway."""
    x0, y0, w, h = box
    has_takeaway = bool(spec.bottom_takeaway)
    col_h = h - 0.85 if has_takeaway else h
    gap = 0.30
    col_w = (w - gap) / 2.0

    for idx, (title, bullets) in enumerate(
        [(spec.left_title, spec.left_bullets), (spec.right_title, spec.right_bullets)]
    ):
        cx = x0 + idx * (col_w + gap)
        bg = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(cx), Inches(y0), Inches(col_w), Inches(col_h))
        set_shape_solid_fill(bg, palette.card_bg, line_color=palette.border, line_pt=0.75)
        disable_shadow(bg)
        set_ca_id(bg, f"{slide_id}.col.{idx}.bg")

        hdr = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(cx), Inches(y0), Inches(col_w), Inches(0.46))
        set_shape_solid_fill(hdr, palette.navy if idx == 0 else palette.accent_blue)
        disable_shadow(hdr)
        set_ca_id(hdr, f"{slide_id}.col.{idx}.hdr")
        style_textbox(
            hdr,
            title,
            font_name=font_name,
            font_size_pt=12.0,
            bold=True,
            color=palette.white,
            anchor=MSO_ANCHOR.MIDDLE,
            margin_lr_in=0.16,
        )

        btb = slide.shapes.add_textbox(Inches(cx + 0.16), Inches(y0 + 0.58), Inches(col_w - 0.32), Inches(col_h - 0.70))
        set_ca_id(btb, f"{slide_id}.col.{idx}.text")
        style_textbox(btb, bullets, font_name=font_name, font_size_pt=11.0, color=palette.slate, bullet_mode=True, space_after_pt=6)

    if has_takeaway:
        ty = y0 + col_h + 0.15
        bar = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x0), Inches(ty), Inches(w), Inches(0.68))
        set_shape_solid_fill(bar, palette.white, line_color=palette.navy, line_pt=1.2)
        disable_shadow(bar)
        set_ca_id(bar, f"{slide_id}.col.takeaway")
        style_textbox(
            bar,
            spec.bottom_takeaway,
            font_name=font_name,
            font_size_pt=11.0,
            bold=True,
            color=palette.navy,
            anchor=MSO_ANCHOR.MIDDLE,
            margin_lr_in=0.18,
        )


def render_text_cards(
    slide,
    spec: TextCardsSpec,
    slide_id: str,
    box: tuple[float, float, float, float],
    palette: ConsultingPalette = DEFAULT_PALETTE,
    font_name: str = LATIN_FONT_PRIMARY,
) -> None:
    """Render quote callout or multi-card pillar / action summary grid."""
    x0, y0, w, h = box

    if spec.quote_text:
        qbox = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x0), Inches(y0 + 0.4), Inches(w), Inches(h - 0.8))
        set_shape_solid_fill(qbox, palette.card_bg, line_color=palette.accent_blue, line_pt=1.5)
        disable_shadow(qbox)
        set_ca_id(qbox, f"{slide_id}.quote.bg")

        qtb = slide.shapes.add_textbox(Inches(x0 + 0.6), Inches(y0 + 0.8), Inches(w - 1.2), Inches(h - 1.6))
        set_ca_id(qtb, f"{slide_id}.quote.text")
        lines = [f'"{spec.quote_text}"']
        if spec.quote_attribution:
            lines.append(f"— {spec.quote_attribution}")
        style_textbox(
            qtb,
            lines,
            font_name=font_name,
            font_size_pt=20.0,
            bold=True,
            color=palette.navy,
            align=PP_ALIGN.CENTER,
            anchor=MSO_ANCHOR.MIDDLE,
            space_after_pt=12,
        )
        return

    cards = spec.cards
    if not cards:
        return

    n = len(cards)
    cols = min(3, n) if n <= 3 else (2 if n == 4 else 3)
    rows = (n + cols - 1) // cols
    gap = 0.24
    cw = (w - gap * (cols - 1)) / cols
    ch = (h - gap * (rows - 1)) / rows

    for idx, item in enumerate(cards):
        r = idx // cols
        c = idx % cols
        cx = x0 + c * (cw + gap)
        cy = y0 + r * (ch + gap)

        bg = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(cx), Inches(cy), Inches(cw), Inches(ch))
        set_shape_solid_fill(bg, palette.card_bg, line_color=palette.border, line_pt=0.75)
        disable_shadow(bg)
        set_ca_id(bg, f"{slide_id}.card.{idx}.bg")

        hdr = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(cx), Inches(cy), Inches(cw), Inches(0.42))
        set_shape_solid_fill(hdr, palette.navy if idx == 0 else palette.slate)
        disable_shadow(hdr)
        set_ca_id(hdr, f"{slide_id}.card.{idx}.hdr")
        style_textbox(
            hdr,
            item.heading,
            font_name=font_name,
            font_size_pt=11.0,
            bold=True,
            color=palette.white,
            anchor=MSO_ANCHOR.MIDDLE,
            margin_lr_in=0.14,
        )

        body_lines = list(item.bullets)
        meta_parts = [p for p in (item.owner, item.timeline) if p]
        if meta_parts:
            body_lines.append(f"Owner / Timing: {' | '.join(meta_parts)}")

        btb = slide.shapes.add_textbox(Inches(cx + 0.14), Inches(cy + 0.50), Inches(cw - 0.28), Inches(ch - 0.60))
        set_ca_id(btb, f"{slide_id}.card.{idx}.text")
        style_textbox(btb, body_lines, font_name=font_name, font_size_pt=10.5, color=palette.slate, bullet_mode=True, space_after_pt=5)
