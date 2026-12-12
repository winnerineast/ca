"""Core PEI L3 native OOXML slide deck builder."""

from __future__ import annotations

from pathlib import Path

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches

from ca.ingest.evidence_store import BM25EvidenceStore
from ca.render.archetypes_builder import (
    render_bar_table,
    render_calculation_bridge,
    render_case_example,
    render_donut_grid,
    render_dumbbell,
    render_estimate_model,
    render_from_to,
    render_harvey_table,
    render_heatmap,
    render_initiative_one_pager,
    render_issue_tree,
    render_marimekko,
    render_numbered_levers,
    render_timeline_roadmap,
)
from ca.render.chart_builder import render_chart
from ca.render.diagram_builder import (
    render_framework_diagram,
    render_kpi_grid,
    render_process_flow,
    render_text_cards,
    render_two_column,
)
from ca.render.ooxml_utils import (
    DEFAULT_PALETTE,
    LATIN_FONT_PRIMARY,
    ConsultingPalette,
    disable_shadow,
    get_ca_id,
    hex_to_rgb,
    set_ca_id,
    set_shape_solid_fill,
    style_textbox,
)
from ca.render.svg_to_ooxml import render_svg_to_ooxml
from ca.render.table_builder import render_table
from ca.render.template_inspector import TemplateProfile, inspect_template
from ca.render.themes import get_theme
from ca.schemas.data_model import DataModelBundle
from ca.schemas.project import RequirementBrief
from ca.schemas.slide_card import (
    BarTableSpec,
    CalculationBridgeSpec,
    CaseExampleSpec,
    DonutGridSpec,
    DumbbellSpec,
    EstimateModelSpec,
    FrameworkDiagramSpec,
    FromToSpec,
    HarveyTableSpec,
    HeatmapSpec,
    InitiativeOnePagerSpec,
    IssueTreeSpec,
    KPIGridSpec,
    LayoutType,
    MarimekkoSpec,
    NativeChartSpec,
    NativeTableSpec,
    NumberedLeversSpec,
    ProcessFlowSpec,
    SlideCard,
    SVGVectorSpec,
    TextCardItem,
    TextCardsSpec,
    TimelineRoadmapSpec,
    TwoColumnSpec,
)
from ca.templates import DEFAULT_MBB_TEMPLATE_PATH
from ca.templates.build_mbb_master import build_mbb_master


def _clear_existing_slides(prs: Presentation) -> None:
    """Remove any template sample slides cleanly while keeping Slide Masters intact."""
    sld_id_lst = prs.slides._sldIdLst
    for sld_id in list(sld_id_lst):
        r_id = sld_id.rId
        prs.part.drop_rel(r_id)
        sld_id_lst.remove(sld_id)


def _palette_from_profile(profile: TemplateProfile) -> ConsultingPalette:
    colors = profile.theme_colors
    return ConsultingPalette(
        navy=hex_to_rgb(colors["dk1"]) if "dk1" in colors else DEFAULT_PALETTE.navy,
        slate=hex_to_rgb(colors["dk2"]) if "dk2" in colors else DEFAULT_PALETTE.slate,
        accent_blue=hex_to_rgb(colors["accent1"]) if "accent1" in colors else DEFAULT_PALETTE.accent_blue,
        positive_teal=hex_to_rgb(colors["accent2"]) if "accent2" in colors else DEFAULT_PALETTE.positive_teal,
        alert_coral=hex_to_rgb(colors["accent3"]) if "accent3" in colors else DEFAULT_PALETTE.alert_coral,
        amber=hex_to_rgb(colors["accent4"]) if "accent4" in colors else DEFAULT_PALETTE.amber,
        muted=hex_to_rgb(colors["accent5"]) if "accent5" in colors else DEFAULT_PALETTE.muted,
        card_bg=hex_to_rgb(colors["lt2"]) if "lt2" in colors else DEFAULT_PALETTE.card_bg,
    )


def _format_speaker_notes(card: SlideCard) -> str:
    st = card.speaker_track
    blocks = [f"[SLIDE {card.slide_id}] {card.action_title}", f"[TIMING] ~{st.timing_sec}s"]
    if st.opening_hook:
        blocks.append(f"[HOOK]\n{st.opening_hook}")
    if st.transition_from_prev:
        blocks.append(f"[TRANSITION]\n{st.transition_from_prev}")
    if st.placement_rationales:
        blocks.append(f"[VISUAL RATIONALE]\n{st.placement_rationales}")
    if st.verbal_elaboration:
        blocks.append(f"[TALK TRACK]\n{st.verbal_elaboration}")
    if st.anticipated_questions:
        qa_lines = "\n".join(f"- {q}" for q in st.anticipated_questions)
        blocks.append(f"[ANTICIPATED Q&A]\n{qa_lines}")
    return "\n\n".join(blocks)


def _build_source_footer(card: SlideCard, evidence_store: BM25EvidenceStore | None) -> str:
    if card.hierarchy.footnote:
        return card.hierarchy.footnote
    parts: list[str] = []
    if card.evidence_ids and evidence_store is not None:
        items = evidence_store.get_by_ids(card.evidence_ids)
        by_id = {i.evidence_id: i for i in items}
        for ev_id in card.evidence_ids:
            item = by_id.get(ev_id)
            if item:
                fname = Path(item.source_file).name
                parts.append(f"{ev_id} ({fname}, {item.location})")
            else:
                parts.append(ev_id)
    elif card.evidence_ids:
        parts.extend(card.evidence_ids)

    if card.modeled_assumptions:
        parts.append("Modeled assumptions: " + "; ".join(card.modeled_assumptions[:2]))

    return f"Source: {'; '.join(parts)}" if parts else "Source: Internal working synthesis"


def _render_cover_slide(
    slide,
    card: SlideCard,
    brief: RequirementBrief | None,
    palette: ConsultingPalette,
    font_name: str,
    slide_w: float,
    slide_h: float,
) -> None:
    bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(slide_w), Inches(slide_h))
    set_shape_solid_fill(bg, palette.navy)
    disable_shadow(bg)
    set_ca_id(bg, f"{card.slide_id}.cover.bg")

    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.85), Inches(1.85), Inches(0.10), Inches(2.85))
    set_shape_solid_fill(bar, palette.accent_blue)
    disable_shadow(bar)
    set_ca_id(bar, f"{card.slide_id}.cover.accent")

    kicker_txt = (card.kicker or (brief.scenario_mode.value if brief else "EXECUTIVE BRIEFING")).upper()
    ktb = slide.shapes.add_textbox(Inches(1.15), Inches(1.80), Inches(10.8), Inches(0.40))
    set_ca_id(ktb, f"{card.slide_id}.kicker")
    style_textbox(ktb, kicker_txt, font_name=font_name, font_size_pt=11.0, bold=True, color=palette.accent_blue)

    ttb = slide.shapes.add_textbox(Inches(1.15), Inches(2.28), Inches(10.8), Inches(1.80))
    set_ca_id(ttb, f"{card.slide_id}.title")
    style_textbox(ttb, card.action_title, font_name=font_name, font_size_pt=32.0, bold=True, color=palette.white)

    subtitle = ""
    if isinstance(card.visual_spec, TextCardsSpec) and card.visual_spec.subtitle:
        subtitle = card.visual_spec.subtitle
    elif card.key_message:
        subtitle = " | ".join(card.key_message[:2])
    if subtitle:
        stb = slide.shapes.add_textbox(Inches(1.15), Inches(4.25), Inches(10.5), Inches(0.95))
        set_ca_id(stb, f"{card.slide_id}.subtitle")
        style_textbox(stb, subtitle, font_name=font_name, font_size_pt=15.0, color=palette.card_bg)

    meta = f"Prepared for: {brief.audience_persona}" if brief else "Confidential Executive Briefing"
    mtb = slide.shapes.add_textbox(Inches(1.15), Inches(6.40), Inches(10.5), Inches(0.45))
    set_ca_id(mtb, f"{card.slide_id}.meta")
    style_textbox(mtb, meta, font_name=font_name, font_size_pt=10.5, color=palette.border)


def _render_section_divider(
    slide,
    card: SlideCard,
    palette: ConsultingPalette,
    font_name: str,
    slide_w: float,
    slide_h: float,
) -> None:
    bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(slide_w), Inches(slide_h))
    set_shape_solid_fill(bg, palette.navy)
    disable_shadow(bg)
    set_ca_id(bg, f"{card.slide_id}.divider.bg")

    ktb = slide.shapes.add_textbox(Inches(1.0), Inches(2.40), Inches(11.0), Inches(0.40))
    set_ca_id(ktb, f"{card.slide_id}.kicker")
    style_textbox(ktb, (card.kicker or "SECTION").upper(), font_name=font_name, font_size_pt=11.0, bold=True, color=palette.accent_blue)

    ttb = slide.shapes.add_textbox(Inches(1.0), Inches(2.90), Inches(11.0), Inches(1.40))
    set_ca_id(ttb, f"{card.slide_id}.title")
    style_textbox(ttb, card.action_title, font_name=font_name, font_size_pt=28.0, bold=True, color=palette.white)

    if card.key_message:
        btb = slide.shapes.add_textbox(Inches(1.0), Inches(4.45), Inches(11.0), Inches(1.00))
        set_ca_id(btb, f"{card.slide_id}.subtitle")
        style_textbox(btb, " — ".join(card.key_message[:2]), font_name=font_name, font_size_pt=13.5, color=palette.card_bg)


def _card_uses_placeholders(card: SlideCard, data_model: DataModelBundle | None) -> bool:
    if card.has_placeholders:
        return True
    if data_model:
        dp_map = {dp.dp_id: dp for dp in data_model.data_points}
        for did in card.data_point_ids:
            dp = dp_map.get(did)
            if dp and (dp.placeholder or dp.value == "?"):
                return True
        for req in data_model.data_requirements:
            if req.slide_id == card.slide_id and req.status != "resolved":
                return True
    return "?" in card.model_dump_json()


def _render_placeholder_badge(slide, slide_id: str, slide_w: float, font_name: str) -> None:
    """Render an amber ILLUSTRATIVE — DATA NEEDED sticker at top-right of placeholder slides."""
    badge_w = 2.85
    badge_h = 0.28
    bx = slide_w - 0.60 - badge_w
    by = 0.24
    badge = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(bx), Inches(by), Inches(badge_w), Inches(badge_h))
    set_shape_solid_fill(badge, hex_to_rgb("#FEF3C7"), line_color=hex_to_rgb("#D97706"), line_pt=1.0)
    disable_shadow(badge)
    set_ca_id(badge, f"{slide_id}.placeholder.badge")
    style_textbox(
        badge,
        "ILLUSTRATIVE — DATA NEEDED",
        font_name=font_name,
        font_size_pt=8.5,
        bold=True,
        color=hex_to_rgb("#92400E"),
        align=PP_ALIGN.CENTER,
        anchor=MSO_ANCHOR.MIDDLE,
        margin_tb_in=0.01,
    )


def render_single_card_on_slide(
    slide,
    card: SlideCard,
    slide_num: int,
    brief: RequirementBrief | None,
    evidence_store: BM25EvidenceStore | None,
    palette: ConsultingPalette,
    font_name: str,
    slide_w: float,
    slide_h: float,
    data_model: DataModelBundle | None = None,
) -> None:
    """Render one SlideCard onto a blank slide with full ca_id tagging and notes."""
    if card.layout_type == LayoutType.COVER:
        _render_cover_slide(slide, card, brief, palette, font_name, slide_w, slide_h)
    elif card.layout_type == LayoutType.SECTION_DIVIDER:
        _render_section_divider(slide, card, palette, font_name, slide_w, slide_h)
    else:
        # Standard MBB Content Header
        margin_x = 0.60
        content_w = slide_w - 2 * margin_x
        has_ph = _card_uses_placeholders(card, data_model)

        kicker_txt = (card.kicker or card.layout_type.value.replace("_", " ")).upper()
        kicker_w = content_w - (3.0 if has_ph else 0.0)
        ktb = slide.shapes.add_textbox(Inches(margin_x), Inches(0.28), Inches(kicker_w), Inches(0.26))
        set_ca_id(ktb, f"{card.slide_id}.kicker")
        style_textbox(ktb, kicker_txt, font_name=font_name, font_size_pt=9.5, bold=True, color=palette.accent_blue, margin_tb_in=0.01)

        if has_ph:
            _render_placeholder_badge(slide, card.slide_id, slide_w, font_name)

        ttb = slide.shapes.add_textbox(Inches(margin_x), Inches(0.52), Inches(content_w), Inches(0.84))
        set_ca_id(ttb, f"{card.slide_id}.title")
        style_textbox(ttb, card.action_title, font_name=font_name, font_size_pt=19.5, bold=True, color=palette.navy, margin_tb_in=0.02)

        rule = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(margin_x), Inches(1.40), Inches(content_w), Inches(0.02))
        set_shape_solid_fill(rule, palette.navy)
        disable_shadow(rule)
        set_ca_id(rule, f"{card.slide_id}.rule")

        has_closing_band = bool(card.basis_strip) or (
            card.conclusion_device in {"so_what_bar", "so_what_line"} and bool(card.so_what_text)
        )
        closing_reserve = 0.64 if has_closing_band else 0.0
        body_box = (margin_x, 1.54, content_w, slide_h - 2.18 - closing_reserve)
        spec = card.visual_spec

        if isinstance(spec, NativeChartSpec):
            insights = spec.takeaway_bullets or card.key_message
            if insights:
                chart_w = content_w * 0.63
                panel_x = margin_x + chart_w + 0.24
                panel_w = content_w - chart_w - 0.24
                render_chart(slide, spec, (margin_x, body_box[1], chart_w, body_box[3]), f"{card.slide_id}.chart.0", palette, font_name)

                p_bg = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(panel_x), Inches(body_box[1]), Inches(panel_w), Inches(body_box[3]))
                set_shape_solid_fill(p_bg, palette.card_bg, line_color=palette.border, line_pt=0.75)
                disable_shadow(p_bg)
                set_ca_id(p_bg, f"{card.slide_id}.insight.bg")

                p_hdr = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(panel_x), Inches(body_box[1]), Inches(panel_w), Inches(0.44))
                set_shape_solid_fill(p_hdr, palette.navy)
                disable_shadow(p_hdr)
                set_ca_id(p_hdr, f"{card.slide_id}.insight.hdr")
                style_textbox(
                    p_hdr,
                    spec.takeaway_headline or "Key Analytical Takeaways",
                    font_name=font_name,
                    font_size_pt=11.0,
                    bold=True,
                    color=palette.white,
                    anchor=MSO_ANCHOR.MIDDLE,
                    margin_lr_in=0.14,
                )

                p_tb = slide.shapes.add_textbox(Inches(panel_x + 0.14), Inches(body_box[1] + 0.54), Inches(panel_w - 0.28), Inches(body_box[3] - 0.66))
                set_ca_id(p_tb, f"{card.slide_id}.insight.text")
                style_textbox(p_tb, insights, font_name=font_name, font_size_pt=11.0, color=palette.slate, bullet_mode=True, space_after_pt=7)
            else:
                render_chart(slide, spec, body_box, f"{card.slide_id}.chart.0", palette, font_name)

        elif isinstance(spec, NativeTableSpec):
            table_h = body_box[3] - (0.78 if card.key_message else 0.0)
            render_table(slide, spec, (body_box[0], body_box[1], body_box[2], table_h), f"{card.slide_id}.table.0", palette, font_name)
            if card.key_message:
                ty = body_box[1] + table_h + 0.12
                callout = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(margin_x), Inches(ty), Inches(content_w), Inches(0.64))
                set_shape_solid_fill(callout, palette.card_bg, line_color=palette.accent_blue, line_pt=1.0)
                disable_shadow(callout)
                set_ca_id(callout, f"{card.slide_id}.table.takeaway")
                style_textbox(callout, "Takeaway: " + " ".join(card.key_message[:2]), font_name=font_name, font_size_pt=10.5, bold=True, color=palette.navy, anchor=MSO_ANCHOR.MIDDLE, margin_lr_in=0.16)

        elif isinstance(spec, KPIGridSpec):
            render_kpi_grid(slide, spec, card.slide_id, body_box, palette, font_name)

        elif isinstance(spec, FrameworkDiagramSpec):
            render_framework_diagram(slide, spec, card.slide_id, body_box, palette, font_name)

        elif isinstance(spec, TwoColumnSpec):
            render_two_column(slide, spec, card.slide_id, body_box, palette, font_name)

        elif isinstance(spec, ProcessFlowSpec):
            render_process_flow(slide, spec, card.slide_id, body_box, palette, font_name)

        elif isinstance(spec, SVGVectorSpec):
            render_svg_to_ooxml(slide, spec.svg_markup, card.slide_id, body_box, palette, font_name)

        elif isinstance(spec, HarveyTableSpec):
            render_harvey_table(slide, spec, card.slide_id, body_box, palette, font_name)

        elif isinstance(spec, HeatmapSpec):
            render_heatmap(slide, spec, card.slide_id, body_box, palette, font_name)

        elif isinstance(spec, BarTableSpec):
            render_bar_table(slide, spec, card.slide_id, body_box, palette, font_name)

        elif isinstance(spec, DumbbellSpec):
            render_dumbbell(slide, spec, card.slide_id, body_box, palette, font_name)

        elif isinstance(spec, MarimekkoSpec):
            render_marimekko(slide, spec, card.slide_id, body_box, palette, font_name)

        elif isinstance(spec, DonutGridSpec):
            render_donut_grid(slide, spec, card.slide_id, body_box, palette, font_name)

        elif isinstance(spec, FromToSpec):
            render_from_to(slide, spec, card.slide_id, body_box, palette, font_name)

        elif isinstance(spec, IssueTreeSpec):
            render_issue_tree(slide, spec, card.slide_id, body_box, palette, font_name)

        elif isinstance(spec, CalculationBridgeSpec):
            render_calculation_bridge(slide, spec, card.slide_id, body_box, palette, font_name)

        elif isinstance(spec, EstimateModelSpec):
            render_estimate_model(slide, spec, card.slide_id, body_box, palette, font_name)

        elif isinstance(spec, NumberedLeversSpec):
            render_numbered_levers(slide, spec, card.slide_id, body_box, palette, font_name)

        elif isinstance(spec, CaseExampleSpec):
            render_case_example(slide, spec, card.slide_id, body_box, palette, font_name)

        elif isinstance(spec, TimelineRoadmapSpec):
            render_timeline_roadmap(slide, spec, card.slide_id, body_box, palette, font_name)

        elif isinstance(spec, InitiativeOnePagerSpec):
            render_initiative_one_pager(slide, spec, card.slide_id, body_box, palette, font_name)

        elif isinstance(spec, TextCardsSpec):
            effective = spec
            if not spec.cards and not spec.quote_text and card.key_message:
                effective = TextCardsSpec(
                    cards=[TextCardItem(heading="Executive Synthesis", bullets=card.key_message)]
                )
            render_text_cards(slide, effective, card.slide_id, body_box, palette, font_name)

        if has_closing_band:
            band_y = body_box[1] + body_box[3] + 0.10
            band_txt = card.so_what_text or card.basis_strip
            if card.conclusion_device == "so_what_bar":
                band = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(margin_x), Inches(band_y), Inches(content_w), Inches(0.50))
                set_shape_solid_fill(band, palette.navy)
                disable_shadow(band)
                set_ca_id(band, f"{card.slide_id}.so_what")
                style_textbox(band, band_txt, font_name=font_name, font_size_pt=10.5, bold=True, color=palette.white, anchor=MSO_ANCHOR.MIDDLE, margin_lr_in=0.14)
            else:
                band = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(margin_x), Inches(band_y), Inches(content_w), Inches(0.48))
                set_shape_solid_fill(band, palette.card_bg, line_color=palette.accent_blue, line_pt=1.0)
                disable_shadow(band)
                set_ca_id(band, f"{card.slide_id}.basis_strip")
                style_textbox(band, band_txt, font_name=font_name, font_size_pt=10.0, bold=bool(card.so_what_text), color=palette.navy, anchor=MSO_ANCHOR.MIDDLE, margin_lr_in=0.14)

        # Standardized Source Footnote & Slide Number
        footer_y = slide_h - 0.44
        ftb = slide.shapes.add_textbox(Inches(margin_x), Inches(footer_y), Inches(content_w - 0.90), Inches(0.30))
        set_ca_id(ftb, f"{card.slide_id}.footer")
        style_textbox(ftb, _build_source_footer(card, evidence_store), font_name=font_name, font_size_pt=8.5, color=palette.muted, margin_tb_in=0.01)

        ntb = slide.shapes.add_textbox(Inches(slide_w - margin_x - 0.75), Inches(footer_y), Inches(0.75), Inches(0.30))
        set_ca_id(ntb, f"{card.slide_id}.pagenum")
        style_textbox(ntb, str(slide_num), font_name=font_name, font_size_pt=9.0, bold=True, color=palette.navy, align=PP_ALIGN.RIGHT, margin_tb_in=0.01)

    # Always write co-source SpeakerTrack to native notesSlides
    notes_tf = slide.notes_slide.notes_text_frame
    notes_tf.text = _format_speaker_notes(card)


def collect_element_map(prs: Presentation) -> dict[str, list[str]]:
    """Return mapping of slide index (1-based) to list of ca_id element tags."""
    out: dict[str, list[str]] = {}
    for idx, slide in enumerate(prs.slides, start=1):
        ids: list[str] = []
        for shape in slide.shapes:
            cid = get_ca_id(shape)
            if cid:
                ids.append(cid)
        out[f"slide_{idx}"] = ids
    return out


def render_deck(
    cards: list[SlideCard],
    output_path: str | Path,
    brief: RequirementBrief | None = None,
    template_path: str | Path | None = None,
    evidence_store: BM25EvidenceStore | None = None,
    theme: str | None = None,
    data_model: DataModelBundle | None = None,
) -> tuple[Path, dict[str, list[str]]]:
    """Render all SlideCards onto a template into a 100% native editable .pptx."""
    using_default_tpl = template_path is None
    tpl = Path(template_path) if template_path else DEFAULT_MBB_TEMPLATE_PATH
    if not tpl.exists():
        build_mbb_master(tpl)

    profile = inspect_template(tpl)
    chosen_theme = theme or (brief.theme.value if brief else None)
    if using_default_tpl or theme:
        tspec = get_theme(chosen_theme)
        palette = tspec.palette
        font_name = tspec.major_font
    else:
        palette = _palette_from_profile(profile)
        font_name = profile.major_font or LATIN_FONT_PRIMARY

    prs = Presentation(str(tpl))
    _clear_existing_slides(prs)
    blank_layout = prs.slide_layouts[profile.blank_layout_index]

    for idx, card in enumerate(cards, start=1):
        slide = prs.slides.add_slide(blank_layout)
        render_single_card_on_slide(
            slide=slide,
            card=card,
            slide_num=idx,
            brief=brief,
            evidence_store=evidence_store,
            palette=palette,
            font_name=font_name,
            slide_w=profile.slide_width_in,
            slide_h=profile.slide_height_in,
            data_model=data_model,
        )

    out_path = Path(output_path).resolve()
    out_path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out_path))
    return out_path, collect_element_map(prs)
