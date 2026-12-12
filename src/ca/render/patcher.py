"""Atomic JSON Patch engine for surgical slide edits by slide_id and ca_id."""

from __future__ import annotations

import shutil
from datetime import datetime, timezone
from pathlib import Path

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.util import Inches, Pt

from ca.ingest.evidence_store import BM25EvidenceStore
from ca.render.ooxml_builder import _palette_from_profile, render_single_card_on_slide
from ca.render.ooxml_utils import (
    LATIN_FONT_PRIMARY,
    find_shape_by_ca_id,
    get_ca_id,
    hex_to_rgb,
)
from ca.render.template_inspector import inspect_template
from ca.schemas.project import RequirementBrief
from ca.schemas.qa import SlidePatch
from ca.schemas.slide_card import SlideCard


def _find_slide_for_patch(prs: Presentation, slide_id: str, ca_id: str = ""):
    """Locate slide matching slide_id (either by ca_id prefix or 1-based sNN index)."""
    if ca_id:
        for slide in prs.slides:
            if find_shape_by_ca_id(slide, ca_id) is not None:
                return slide, list(prs.slides).index(slide)

    prefix = f"{slide_id}."
    for idx, slide in enumerate(prs.slides):
        for shape in slide.shapes:
            cid = get_ca_id(shape)
            if cid and cid.startswith(prefix):
                return slide, idx

    # Fallback: parse trailing digits like s03 -> index 2, or numeric "3" -> index 2
    digits = "".join(ch for ch in slide_id if ch.isdigit())
    if digits:
        pos = int(digits) - 1
        if 0 <= pos < len(prs.slides):
            return prs.slides[pos], pos

    raise KeyError(f"Slide '{slide_id}' (ca_id='{ca_id}') not found in presentation.")


def _clear_slide_shapes(slide) -> None:
    sp_tree = slide.shapes._spTree
    for shape in list(slide.shapes):
        sp_tree.remove(shape._element)


def apply_slide_patches(
    pptx_path: str | Path,
    patches: list[SlidePatch],
    backup_dir: str | Path | None = None,
    cards_by_id: dict[str, SlideCard] | None = None,
    brief: RequirementBrief | None = None,
    evidence_store: BM25EvidenceStore | None = None,
    template_path: str | Path | None = None,
) -> tuple[Path, Path | None, list[str]]:
    """Apply deterministic element-level patches to an existing .pptx with automatic backup."""
    target = Path(pptx_path).resolve()
    if not target.exists():
        raise FileNotFoundError(f"PPTX not found for patching: {target}")

    backup_path: Path | None = None
    if backup_dir is not None:
        bdir = Path(backup_dir).resolve()
        bdir.mkdir(parents=True, exist_ok=True)
        stamp = datetime.now(timezone.utc).strftime("%Y%m%d_%H%M%S_%f")
        backup_path = bdir / f"{target.stem}_{stamp}.pptx"
        shutil.copy2(target, backup_path)

    prs = Presentation(str(target))
    applied_log: list[str] = []

    for patch in patches:
        slide, slide_idx = _find_slide_for_patch(prs, patch.slide_id, patch.ca_id)

        if patch.op == "update_notes":
            notes_tf = slide.notes_slide.notes_text_frame
            notes_tf.text = str(patch.value or "")
            applied_log.append(f"{patch.slide_id}: updated notesSlides")
            continue

        if patch.op == "rerender_slide":
            if not cards_by_id or patch.slide_id not in cards_by_id:
                raise KeyError(f"rerender_slide requires SlideCard for '{patch.slide_id}'.")
            card = cards_by_id[patch.slide_id]
            tpl = Path(template_path) if template_path else None
            profile = inspect_template(tpl)
            palette = _palette_from_profile(profile)
            font_name = profile.major_font or LATIN_FONT_PRIMARY
            _clear_slide_shapes(slide)
            render_single_card_on_slide(
                slide=slide,
                card=card,
                slide_num=slide_idx + 1,
                brief=brief,
                evidence_store=evidence_store,
                palette=palette,
                font_name=font_name,
                slide_w=profile.slide_width_in,
                slide_h=profile.slide_height_in,
            )
            applied_log.append(f"{patch.slide_id}: rerendered full slide")
            continue

        shape = find_shape_by_ca_id(slide, patch.ca_id)
        if shape is None:
            raise KeyError(f"Element ca_id='{patch.ca_id}' not found on slide '{patch.slide_id}'.")

        if patch.op == "set_text":
            if not shape.has_text_frame:
                raise ValueError(f"Element '{patch.ca_id}' does not have a text frame.")
            lines = patch.value if isinstance(patch.value, list) else [str(patch.value)]
            tf = shape.text_frame
            # Preserve first run font formatting where available
            first_font = None
            if tf.paragraphs and tf.paragraphs[0].runs:
                r0 = tf.paragraphs[0].runs[0]
                first_font = (
                    r0.font.name,
                    r0.font.size,
                    r0.font.bold,
                    r0.font.color.rgb if r0.font.color and r0.font.color.type else None,
                )
            tf.clear()
            for idx, line in enumerate(lines):
                p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
                run = p.add_run()
                run.text = str(line)
                if first_font:
                    fname, fsize, fbold, frgb = first_font
                    if fname:
                        run.font.name = fname
                    if fsize:
                        run.font.size = fsize
                    if fbold is not None:
                        run.font.bold = fbold
                    if frgb is not None:
                        run.font.color.rgb = frgb
            applied_log.append(f"{patch.ca_id}: set_text")

        elif patch.op == "set_font_size":
            if not shape.has_text_frame:
                raise ValueError(f"Element '{patch.ca_id}' does not have a text frame.")
            pt_val = float(patch.value)
            for p in shape.text_frame.paragraphs:
                for run in p.runs:
                    run.font.size = Pt(pt_val)
            applied_log.append(f"{patch.ca_id}: set_font_size={pt_val}pt")

        elif patch.op == "move_resize":
            if not isinstance(patch.value, dict):
                raise ValueError("move_resize value must be a dict with optional left/top/width/height (inches).")
            if "left" in patch.value:
                shape.left = Inches(float(patch.value["left"]))
            if "top" in patch.value:
                shape.top = Inches(float(patch.value["top"]))
            if "width" in patch.value:
                shape.width = Inches(float(patch.value["width"]))
            if "height" in patch.value:
                shape.height = Inches(float(patch.value["height"]))
            applied_log.append(f"{patch.ca_id}: move_resize")

        elif patch.op == "set_color":
            if not isinstance(patch.value, dict):
                raise ValueError("set_color value must be dict with optional fill_hex and/or text_hex.")
            if "fill_hex" in patch.value:
                shape.fill.solid()
                shape.fill.fore_color.rgb = hex_to_rgb(str(patch.value["fill_hex"]))
            if "text_hex" in patch.value and shape.has_text_frame:
                rgb = hex_to_rgb(str(patch.value["text_hex"]))
                for p in shape.text_frame.paragraphs:
                    for run in p.runs:
                        run.font.color.rgb = rgb
            applied_log.append(f"{patch.ca_id}: set_color")

        elif patch.op == "update_table_cell":
            if not shape.has_table or not isinstance(patch.value, dict):
                raise ValueError("update_table_cell requires a table shape and {row, col, text} dict.")
            r = int(patch.value["row"])
            c = int(patch.value["col"])
            new_text = str(patch.value["text"])
            cell = shape.table.cell(r, c)
            tf = cell.text_frame
            if tf.paragraphs and tf.paragraphs[0].runs:
                tf.paragraphs[0].runs[0].text = new_text
            else:
                tf.text = new_text
            applied_log.append(f"{patch.ca_id}: update_table_cell({r},{c})")

        elif patch.op == "update_chart_series":
            if not shape.has_chart or not isinstance(patch.value, dict):
                raise ValueError("update_chart_series requires a chart shape and dict value.")
            chart = shape.chart
            plot = chart.plots[0]
            categories = list(patch.value.get("categories", [str(c.label) for c in plot.categories]))
            target_name = patch.value.get("series_name")
            target_idx = patch.value.get("series_index", 0)
            new_vals = [float(v) for v in patch.value["values"]]

            new_data = CategoryChartData()
            new_data.categories = categories
            replaced = False
            for idx, existing_s in enumerate(chart.series):
                match = (target_name is not None and existing_s.name == target_name) or (
                    target_name is None and idx == int(target_idx)
                )
                if match:
                    new_data.add_series(target_name or existing_s.name, new_vals)
                    replaced = True
                else:
                    new_data.add_series(existing_s.name, list(existing_s.values))
            if not replaced:
                new_data.add_series(str(target_name or f"Series {len(chart.series) + 1}"), new_vals)
            chart.replace_data(new_data)
            applied_log.append(f"{patch.ca_id}: update_chart_series")

        elif patch.op == "delete_element":
            sp_tree = slide.shapes._spTree
            sp_tree.remove(shape._element)
            applied_log.append(f"{patch.ca_id}: delete_element")

    prs.save(str(target))
    return target, backup_path, applied_log
