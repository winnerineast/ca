"""Controlled geometric SVG -> native editable OOXML shape mapper."""

from __future__ import annotations

import re
from xml.etree import ElementTree as ET

from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches
from svgpathtools import parse_path

from ca.render.ooxml_utils import (
    DEFAULT_PALETTE,
    LATIN_FONT_PRIMARY,
    ConsultingPalette,
    disable_shadow,
    hex_to_rgb,
    set_ca_id,
    set_shape_solid_fill,
    style_textbox,
)


def _num(val: str | None, default: float = 0.0) -> float:
    if not val:
        return default
    cleaned = re.sub(r"[^0-9.\-]", "", val)
    try:
        return float(cleaned)
    except ValueError:
        return default


def _parse_viewbox(root: ET.Element) -> tuple[float, float]:
    vb = root.get("viewBox")
    if vb:
        parts = [float(p) for p in re.split(r"[\s,]+", vb.strip()) if p]
        if len(parts) == 4 and parts[2] > 0 and parts[3] > 0:
            return parts[2], parts[3]
    w = _num(root.get("width"), 960.0) or 960.0
    h = _num(root.get("height"), 540.0) or 540.0
    return w, h


def render_svg_to_ooxml(
    slide,
    svg_markup: str,
    slide_id: str,
    box: tuple[float, float, float, float],
    palette: ConsultingPalette = DEFAULT_PALETTE,
    font_name: str = LATIN_FONT_PRIMARY,
) -> list:
    """Convert constrained geometric SVG primitives into native editable PowerPoint shapes."""
    root = ET.fromstring(svg_markup.strip())
    vb_w, vb_h = _parse_viewbox(root)
    x0, y0, target_w, target_h = box
    scale_x = target_w / vb_w
    scale_y = target_h / vb_h

    created = []
    idx = 0

    for elem in root.iter():
        tag = elem.tag.split("}")[-1].lower()
        fill_attr = elem.get("fill", "#F1F5F9")
        stroke_attr = elem.get("stroke", "")
        fill_rgb = None if fill_attr.lower() == "none" else hex_to_rgb(fill_attr)
        stroke_rgb = hex_to_rgb(stroke_attr) if stroke_attr and stroke_attr.lower() != "none" else None

        if tag == "rect":
            rx = _num(elem.get("x")) * scale_x + x0
            ry = _num(elem.get("y")) * scale_y + y0
            rw = max(0.05, _num(elem.get("width"), 40) * scale_x)
            rh = max(0.05, _num(elem.get("height"), 20) * scale_y)
            shp_type = MSO_SHAPE.ROUNDED_RECTANGLE if _num(elem.get("rx")) > 0 else MSO_SHAPE.RECTANGLE
            shp = slide.shapes.add_shape(shp_type, Inches(rx), Inches(ry), Inches(rw), Inches(rh))
            if fill_rgb:
                set_shape_solid_fill(shp, fill_rgb, line_color=stroke_rgb, line_pt=1.0)
            else:
                shp.fill.background()
                if stroke_rgb:
                    shp.line.color.rgb = stroke_rgb
            disable_shadow(shp)
            set_ca_id(shp, f"{slide_id}.svg.{idx}")
            created.append(shp)
            idx += 1

        elif tag in {"circle", "ellipse"}:
            cx = _num(elem.get("cx"))
            cy = _num(elem.get("cy"))
            rx_raw = _num(elem.get("r")) if tag == "circle" else _num(elem.get("rx"))
            ry_raw = _num(elem.get("r")) if tag == "circle" else _num(elem.get("ry"))
            sx = (cx - rx_raw) * scale_x + x0
            sy = (cy - ry_raw) * scale_y + y0
            sw = max(0.05, 2 * rx_raw * scale_x)
            sh = max(0.05, 2 * ry_raw * scale_y)
            shp = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(sx), Inches(sy), Inches(sw), Inches(sh))
            set_shape_solid_fill(shp, fill_rgb or palette.accent_blue, line_color=stroke_rgb)
            disable_shadow(shp)
            set_ca_id(shp, f"{slide_id}.svg.{idx}")
            created.append(shp)
            idx += 1

        elif tag == "path":
            d = elem.get("d", "").strip()
            if not d:
                continue
            path_obj = parse_path(d)
            xmin, xmax, ymin, ymax = path_obj.bbox()
            pw = max(0.05, (xmax - xmin) * scale_x)
            ph = max(0.05, (ymax - ymin) * scale_y)
            px = xmin * scale_x + x0
            py = ymin * scale_y + y0
            shp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(px), Inches(py), Inches(pw), Inches(ph))
            set_shape_solid_fill(shp, fill_rgb or palette.card_bg, line_color=stroke_rgb or palette.navy)
            disable_shadow(shp)
            set_ca_id(shp, f"{slide_id}.svg.{idx}")
            created.append(shp)
            idx += 1

        elif tag == "text":
            txt = "".join(elem.itertext()).strip()
            if not txt:
                continue
            tx = _num(elem.get("x")) * scale_x + x0
            ty = max(y0, (_num(elem.get("y")) - 14) * scale_y + y0)
            tb = slide.shapes.add_textbox(Inches(tx), Inches(ty), Inches(max(1.0, target_w * 0.4)), Inches(0.45))
            set_ca_id(tb, f"{slide_id}.svg.{idx}")
            style_textbox(
                tb,
                txt,
                font_name=font_name,
                font_size_pt=max(8.5, min(18.0, _num(elem.get("font-size"), 12.0))),
                bold="bold" in (elem.get("font-weight", "").lower()),
                color=hex_to_rgb(elem.get("fill", "#0B2545")),
                align=PP_ALIGN.LEFT,
                anchor=MSO_ANCHOR.TOP,
            )
            created.append(tb)
            idx += 1

    return created
