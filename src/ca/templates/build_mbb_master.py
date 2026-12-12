"""Generator for the built-in 16:9 English MBB consulting default Slide Master."""

from __future__ import annotations

from pathlib import Path

from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Inches

from ca.templates import DEFAULT_MBB_TEMPLATE_PATH

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"

THEME_COLORS: dict[str, str] = {
    "dk1": "0B2545",
    "lt1": "FFFFFF",
    "dk2": "334155",
    "lt2": "F1F5F9",
    "accent1": "0284C7",
    "accent2": "0F766E",
    "accent3": "B91C1C",
    "accent4": "D97706",
    "accent5": "64748B",
    "accent6": "0B2545",
}


def _update_theme_xml(prs: Presentation) -> None:
    """Update theme1.xml colors and Latin font pairings (Segoe UI / Arial)."""
    master = prs.slide_masters[0]
    theme_part = None
    for rel in master.part.rels.values():
        if "theme" in rel.reltype:
            theme_part = rel.target_part
            break
    if theme_part is None:
        return

    root = etree.fromstring(theme_part.blob)

    clr_scheme = root.find(f".//{{{A_NS}}}clrScheme")
    if clr_scheme is not None:
        clr_scheme.set("name", "ConsultantAgentMBB")
        for tag, hex_val in THEME_COLORS.items():
            node = clr_scheme.find(f"{{{A_NS}}}{tag}")
            if node is None:
                continue
            for child in list(node):
                node.remove(child)
            srgb = etree.SubElement(node, f"{{{A_NS}}}srgbClr")
            srgb.set("val", hex_val)

    for font_tag in ("majorFont", "minorFont"):
        font_node = root.find(f".//{{{A_NS}}}{font_tag}")
        if font_node is None:
            continue
        latin = font_node.find(f"{{{A_NS}}}latin")
        if latin is None:
            latin = etree.SubElement(font_node, f"{{{A_NS}}}latin")
        latin.set("typeface", "Segoe UI")

    theme_part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def build_mbb_master(output_path: str | Path | None = None) -> Path:
    """Build and save the 16:9 English MBB consulting default master PPTX."""
    target = Path(output_path) if output_path else DEFAULT_MBB_TEMPLATE_PATH
    target.parent.mkdir(parents=True, exist_ok=True)

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    _update_theme_xml(prs)

    # Set clean white background on master
    master = prs.slide_masters[0]
    bg = master.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    # Rename standard layouts cleanly while leaving a blank slide deck ready for rendering
    prs.save(str(target))
    return target


if __name__ == "__main__":
    out = build_mbb_master()
    print(f"Built MBB master template: {out}")
