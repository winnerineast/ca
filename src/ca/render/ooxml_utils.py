"""Shared OOXML helpers, English Latin typography constants, palette, and ca_id tagging."""

from __future__ import annotations

from dataclasses import dataclass
from typing import Iterable

from lxml import etree
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
CA_ID_PREFIX = "ca_id="


@dataclass(frozen=True)
class ConsultingPalette:
    """English MBB executive color palette."""

    navy: RGBColor = RGBColor(0x0B, 0x25, 0x45)
    slate: RGBColor = RGBColor(0x33, 0x41, 0x55)
    muted: RGBColor = RGBColor(0x64, 0x74, 0x8B)
    accent_blue: RGBColor = RGBColor(0x02, 0x84, 0xC7)
    positive_teal: RGBColor = RGBColor(0x0F, 0x76, 0x6E)
    alert_coral: RGBColor = RGBColor(0xB9, 0x1C, 0x1C)
    amber: RGBColor = RGBColor(0xD9, 0x77, 0x06)
    card_bg: RGBColor = RGBColor(0xF1, 0xF5, 0xF9)
    zebra_bg: RGBColor = RGBColor(0xF8, 0xFA, 0xFC)
    border: RGBColor = RGBColor(0xCB, 0xD5, 0xE1)
    white: RGBColor = RGBColor(0xFF, 0xFF, 0xFF)


DEFAULT_PALETTE = ConsultingPalette()
LATIN_FONT_PRIMARY = "Segoe UI"
LATIN_FONT_FALLBACK = "Arial"


def hex_to_rgb(hex_str: str) -> RGBColor:
    cleaned = hex_str.strip().lstrip("#")
    if len(cleaned) != 6:
        return DEFAULT_PALETTE.navy
    return RGBColor(int(cleaned[0:2], 16), int(cleaned[2:4], 16), int(cleaned[4:6], 16))


def set_ca_id(shape, ca_id: str) -> None:
    """Persist semantic element ID inside OOXML cNvPr descr attribute."""
    el = shape._element
    c_nv_pr = el.find(f".//{{{P_NS}}}cNvPr")
    if c_nv_pr is not None:
        c_nv_pr.set("descr", f"{CA_ID_PREFIX}{ca_id}")


def get_ca_id(shape) -> str | None:
    """Read semantic element ID from OOXML cNvPr descr attribute."""
    el = shape._element
    c_nv_pr = el.find(f".//{{{P_NS}}}cNvPr")
    if c_nv_pr is None:
        return None
    descr = c_nv_pr.get("descr", "")
    if descr.startswith(CA_ID_PREFIX):
        return descr[len(CA_ID_PREFIX) :].strip()
    return None


def find_shape_by_ca_id(slide, ca_id: str):
    """Find a shape on a slide matching ca_id."""
    for shape in slide.shapes:
        if get_ca_id(shape) == ca_id:
            return shape
    return None


def style_textbox(
    shape,
    text: str | Iterable[str],
    *,
    font_name: str = LATIN_FONT_PRIMARY,
    font_size_pt: float = 11.5,
    bold: bool = False,
    italic: bool = False,
    color: RGBColor = DEFAULT_PALETTE.slate,
    align: PP_ALIGN = PP_ALIGN.LEFT,
    anchor: MSO_ANCHOR = MSO_ANCHOR.TOP,
    bullet_mode: bool = False,
    space_after_pt: float = 4.0,
    margin_lr_in: float = 0.06,
    margin_tb_in: float = 0.04,
) -> None:
    """Populate and style a text frame cleanly using Latin typography."""
    tf = shape.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = Inches(margin_lr_in)
    tf.margin_right = Inches(margin_lr_in)
    tf.margin_top = Inches(margin_tb_in)
    tf.margin_bottom = Inches(margin_tb_in)

    lines = [text] if isinstance(text, str) else list(text)
    if not lines:
        lines = [""]

    for idx, line in enumerate(lines):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = align
        p.space_after = Pt(space_after_pt)
        content = f"• {line}" if bullet_mode and line and not line.lstrip().startswith("•") else line
        run = p.add_run()
        run.text = content
        run.font.name = font_name
        run.font.size = Pt(font_size_pt)
        run.font.bold = bold
        run.font.italic = italic
        run.font.color.rgb = color


def set_shape_solid_fill(shape, color: RGBColor, line_color: RGBColor | None = None, line_pt: float = 1.0) -> None:
    """Apply clean solid fill and optional hairline border to a shape."""
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    if line_color is None:
        shape.line.fill.background()
    else:
        shape.line.color.rgb = line_color
        shape.line.width = Pt(line_pt)


def disable_shadow(shape) -> None:
    """Remove default OOXML drop shadow if present."""
    sp_pr = shape._element.find(f"{{{P_NS}}}spPr")
    if sp_pr is None:
        return
    eff = sp_pr.find(f"{{{A_NS}}}effectLst")
    if eff is not None:
        sp_pr.remove(eff)
    etree.SubElement(sp_pr, f"{{{A_NS}}}effectLst")
