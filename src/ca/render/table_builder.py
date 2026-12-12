"""Styled native OOXML table builder."""

from __future__ import annotations

from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

from ca.render.ooxml_utils import (
    DEFAULT_PALETTE,
    LATIN_FONT_PRIMARY,
    ConsultingPalette,
    set_ca_id,
)
from ca.schemas.slide_card import NativeTableSpec


def _is_numeric_cell(text: str) -> bool:
    stripped = text.strip().replace(",", "").replace("$", "").replace("%", "").replace("x", "").replace("X", "")
    if not stripped:
        return False
    try:
        float(stripped)
        return True
    except ValueError:
        return False


def render_table(
    slide,
    spec: NativeTableSpec,
    box: tuple[float, float, float, float],
    ca_id: str,
    palette: ConsultingPalette = DEFAULT_PALETTE,
    font_name: str = LATIN_FONT_PRIMARY,
):
    """Render a native styled PowerPoint table with navy header and zebra rows."""
    n_cols = len(spec.headers)
    n_rows = 1 + len(spec.rows)
    left, top, width, height = (Inches(v) for v in box)

    graphic_frame = slide.shapes.add_table(n_rows, n_cols, left, top, width, height)
    set_ca_id(graphic_frame, ca_id)
    table = graphic_frame.table

    # Distribute column widths evenly (slightly wider first column if multi-column)
    if n_cols >= 3:
        first_w = width * 0.28
        other_w = (width - first_w) / (n_cols - 1)
        table.columns[0].width = int(first_w)
        for c in range(1, n_cols):
            table.columns[c].width = int(other_w)
    else:
        col_w = int(width / max(1, n_cols))
        for c in range(n_cols):
            table.columns[c].width = col_w

    numeric_cols = set(spec.numeric_columns)
    if not numeric_cols and spec.rows:
        for col_idx in range(n_cols):
            sample_vals = [r[col_idx] for r in spec.rows if col_idx < len(r) and r[col_idx].strip()]
            if sample_vals and all(_is_numeric_cell(v) for v in sample_vals):
                numeric_cols.add(col_idx)

    # Header row
    for c_idx, header_text in enumerate(spec.headers):
        cell = table.cell(0, c_idx)
        cell.fill.solid()
        cell.fill.fore_color.rgb = palette.navy
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf = cell.text_frame
        tf.clear()
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.RIGHT if c_idx in numeric_cols else PP_ALIGN.LEFT
        run = p.add_run()
        run.text = header_text
        run.font.name = font_name
        run.font.size = Pt(10.5)
        run.font.bold = True
        run.font.color.rgb = palette.white

    # Body rows
    for r_offset, row_data in enumerate(spec.rows):
        r_idx = r_offset + 1
        is_last_highlight = spec.highlight_last_row and r_offset == len(spec.rows) - 1
        bg_color = palette.card_bg if is_last_highlight else (palette.zebra_bg if r_offset % 2 == 1 else palette.white)

        for c_idx in range(n_cols):
            cell = table.cell(r_idx, c_idx)
            cell.fill.solid()
            cell.fill.fore_color.rgb = bg_color
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            val = row_data[c_idx] if c_idx < len(row_data) else ""
            tf = cell.text_frame
            tf.clear()
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.RIGHT if c_idx in numeric_cols else PP_ALIGN.LEFT
            run = p.add_run()
            run.text = val
            run.font.name = font_name
            run.font.size = Pt(10.0)
            run.font.bold = is_last_highlight or c_idx == 0
            run.font.color.rgb = palette.navy if is_last_highlight else palette.slate

    return graphic_frame
