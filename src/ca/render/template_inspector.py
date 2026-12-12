"""Corporate and built-in PPTX template inspector."""

from __future__ import annotations

from pathlib import Path

from lxml import etree
from pptx import Presentation
from pydantic import BaseModel, Field

from ca.templates import DEFAULT_MBB_TEMPLATE_PATH
from ca.templates.build_mbb_master import build_mbb_master

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
EMU_PER_INCH = 914400.0


class PlaceholderSlot(BaseModel):
    """Extracted placeholder metadata and coordinates in inches."""

    idx: int
    name: str
    placeholder_type: str
    left_in: float
    top_in: float
    width_in: float
    height_in: float


class LayoutProfile(BaseModel):
    """Extracted slideLayout metadata."""

    layout_index: int
    name: str
    semantic_role: str
    placeholders: list[PlaceholderSlot] = Field(default_factory=list)


class TemplateProfile(BaseModel):
    """Full parsed Slide Master and Layout profile for a .pptx template."""

    template_path: str
    slide_width_in: float
    slide_height_in: float
    theme_colors: dict[str, str] = Field(default_factory=dict)
    major_font: str = "Segoe UI"
    minor_font: str = "Segoe UI"
    blank_layout_index: int = 6
    layouts: list[LayoutProfile] = Field(default_factory=list)


def _infer_role(name: str) -> str:
    low = name.lower()
    if "title slide" in low or "cover" in low:
        return "cover"
    if "section" in low:
        return "section_divider"
    if "two content" in low or "comparison" in low:
        return "two_column_comparison"
    if "blank" in low:
        return "blank"
    if "title only" in low:
        return "title_only"
    return "content"


def inspect_template(template_path: str | Path | None = None) -> TemplateProfile:
    """Parse SlideMaster, theme colors, fonts, and slideLayouts from a .pptx file."""
    if template_path is None:
        resolved = DEFAULT_MBB_TEMPLATE_PATH
        if not resolved.exists():
            build_mbb_master(resolved)
    else:
        resolved = Path(template_path).resolve()
        if not resolved.exists():
            raise FileNotFoundError(f"Template PPTX not found: {resolved}")

    prs = Presentation(str(resolved))
    master = prs.slide_masters[0]

    theme_colors: dict[str, str] = {}
    major_font = "Segoe UI"
    minor_font = "Segoe UI"
    for rel in master.part.rels.values():
        if "theme" in rel.reltype:
            root = etree.fromstring(rel.target_part.blob)
            clr_scheme = root.find(f".//{{{A_NS}}}clrScheme")
            if clr_scheme is not None:
                for child in clr_scheme:
                    tag = etree.QName(child.tag).localname
                    srgb = child.find(f"{{{A_NS}}}srgbClr")
                    sys_clr = child.find(f"{{{A_NS}}}sysClr")
                    if srgb is not None and srgb.get("val"):
                        theme_colors[tag] = f"#{srgb.get('val')}"
                    elif sys_clr is not None and sys_clr.get("lastClr"):
                        theme_colors[tag] = f"#{sys_clr.get('lastClr')}"
            maj = root.find(f".//{{{A_NS}}}majorFont/{{{A_NS}}}latin")
            min_f = root.find(f".//{{{A_NS}}}minorFont/{{{A_NS}}}latin")
            if maj is not None and maj.get("typeface"):
                major_font = maj.get("typeface")
            if min_f is not None and min_f.get("typeface"):
                minor_font = min_f.get("typeface")
            break

    layouts: list[LayoutProfile] = []
    blank_idx = 0
    for idx, layout in enumerate(prs.slide_layouts):
        role = _infer_role(layout.name)
        if role == "blank":
            blank_idx = idx
        slots: list[PlaceholderSlot] = []
        for ph in layout.placeholders:
            slots.append(
                PlaceholderSlot(
                    idx=ph.placeholder_format.idx,
                    name=ph.name,
                    placeholder_type=str(ph.placeholder_format.type),
                    left_in=round(ph.left / EMU_PER_INCH, 3),
                    top_in=round(ph.top / EMU_PER_INCH, 3),
                    width_in=round(ph.width / EMU_PER_INCH, 3),
                    height_in=round(ph.height / EMU_PER_INCH, 3),
                )
            )
        layouts.append(
            LayoutProfile(
                layout_index=idx,
                name=layout.name,
                semantic_role=role,
                placeholders=slots,
            )
        )

    if not any(lay.semantic_role == "blank" for lay in layouts) and layouts:
        # Fallback to layout with fewest placeholders
        blank_idx = min(layouts, key=lambda lay: len(lay.placeholders)).layout_index

    return TemplateProfile(
        template_path=str(resolved),
        slide_width_in=round(prs.slide_width / EMU_PER_INCH, 3),
        slide_height_in=round(prs.slide_height / EMU_PER_INCH, 3),
        theme_colors=theme_colors,
        major_font=major_font,
        minor_font=minor_font,
        blank_layout_index=blank_idx,
        layouts=layouts,
    )
