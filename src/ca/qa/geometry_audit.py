"""Layer-1 deterministic OOXML geometry, overlap, clipping, and Latin font overflow audit."""

from __future__ import annotations

from pathlib import Path

from PIL import ImageFont
from pptx import Presentation

from ca.render.ooxml_utils import get_ca_id
from ca.schemas.qa import AuditIssue, LintSeverity, SlidePatch

EMU_PER_INCH = 914400.0


def _load_latin_font(font_name: str, size_pt: float) -> ImageFont.FreeTypeFont | ImageFont.ImageFont:
    px = max(8, int(round(size_pt * (96.0 / 72.0))))
    candidates = [
        f"{font_name}.ttf",
        "segoeui.ttf",
        "arial.ttf",
        r"C:\Windows\Fonts\segoeui.ttf",
        r"C:\Windows\Fonts\arial.ttf",
    ]
    for path in candidates:
        try:
            return ImageFont.truetype(path, px)
        except OSError:
            continue
    return ImageFont.load_default()


def _estimate_wrapped_lines(text: str, box_w_in: float, font: ImageFont.FreeTypeFont | ImageFont.ImageFont, size_pt: float) -> int:
    usable_px = max(24.0, (box_w_in - 0.14) * 96.0)
    total_lines = 0
    for para in text.splitlines():
        if not para.strip():
            total_lines += 1
            continue
        words = para.split()
        cur = ""
        lines_in_para = 1
        for word in words:
            candidate = f"{cur} {word}".strip()
            try:
                w_px = font.getlength(candidate)
            except Exception:
                w_px = len(candidate) * (size_pt * 0.55)
            if w_px <= usable_px or not cur:
                cur = candidate
            else:
                lines_in_para += 1
                cur = word
        total_lines += lines_in_para
    return max(1, total_lines)


def _is_container_shape(shape, ca_id: str | None, slide_area: float) -> bool:
    if ca_id and any(
        ca_id.endswith(suffix)
        for suffix in (
            ".bg",
            ".container",
            ".rule",
            ".bar",
            ".dot",
            ".dot.fill",
            ".dot0",
            ".dot1",
            ".center",
            ".hdr",
            ".accent",
        )
    ):
        return True
    if ca_id and ".tree.conn" in ca_id:
        return True
    if not shape.has_text_frame and not shape.has_chart and not shape.has_table:
        area = (shape.width / EMU_PER_INCH) * (shape.height / EMU_PER_INCH)
        if area >= slide_area * 0.12 or (shape.height / EMU_PER_INCH) < 0.08:
            return True
    return False


def _overlap_area(a: tuple[float, float, float, float], b: tuple[float, float, float, float]) -> float:
    ax1, ay1, ax2, ay2 = a
    bx1, by1, bx2, by2 = b
    ix = max(0.0, min(ax2, bx2) - max(ax1, bx1))
    iy = max(0.0, min(ay2, by2) - max(ay1, by1))
    return ix * iy


def audit_pptx_geometry(pptx_path: str | Path) -> list[AuditIssue]:
    """Audit slide elements for unintended overlaps, clipping, Latin text overflow, and missing titles/footers."""
    target = Path(pptx_path).resolve()
    prs = Presentation(str(target))
    slide_w = prs.slide_width / EMU_PER_INCH
    slide_h = prs.slide_height / EMU_PER_INCH
    slide_area = slide_w * slide_h
    issues: list[AuditIssue] = []

    for s_idx, slide in enumerate(prs.slides, start=1):
        default_sid = f"s{s_idx:02d}"
        slide_id = default_sid
        ca_ids_on_slide: list[str] = []
        boxes: list[tuple[str, tuple[float, float, float, float], object]] = []
        is_cover_or_divider = False

        for sh_idx, shape in enumerate(slide.shapes):
            cid = get_ca_id(shape)
            if cid:
                ca_ids_on_slide.append(cid)
                if "." in cid:
                    slide_id = cid.split(".", 1)[0]
                if cid.endswith(".cover.bg") or cid.endswith(".divider.bg"):
                    is_cover_or_divider = True
            eff_id = cid or f"{slide_id}.shape.{sh_idx}"

            x1 = shape.left / EMU_PER_INCH
            y1 = shape.top / EMU_PER_INCH
            w = shape.width / EMU_PER_INCH
            h = shape.height / EMU_PER_INCH
            x2 = x1 + w
            y2 = y1 + h

            # Canvas clipping check (ignore full-bleed cover/divider backgrounds)
            if not (cid and (cid.endswith(".cover.bg") or cid.endswith(".divider.bg"))):
                if x1 < -0.02 or y1 < -0.02 or x2 > slide_w + 0.02 or y2 > slide_h + 0.02:
                    issues.append(
                        AuditIssue(
                            slide_id=slide_id,
                            ca_id=eff_id,
                            severity=LintSeverity.ERROR,
                            category="clipping",
                            description=f"Element '{eff_id}' extends outside slide canvas ({x1:.2f},{y1:.2f})-({x2:.2f},{y2:.2f}).",
                            suggested_patch=SlidePatch(
                                slide_id=slide_id,
                                ca_id=eff_id,
                                op="move_resize",
                                value={
                                    "left": round(max(0.4, min(x1, slide_w - 1.0)), 2),
                                    "top": round(max(0.3, min(y1, slide_h - 0.8)), 2),
                                    "width": round(min(w, slide_w - 0.8), 2),
                                    "height": round(min(h, slide_h - 0.8), 2),
                                },
                            ),
                        )
                    )

            # Latin text overflow heuristic
            if shape.has_text_frame and shape.text_frame.text.strip():
                txt = shape.text_frame.text.strip()
                pt_size = 11.5
                fname = "Segoe UI"
                for p in shape.text_frame.paragraphs:
                    for r in p.runs:
                        if r.font.size:
                            pt_size = r.font.size.pt
                        if r.font.name:
                            fname = r.font.name
                        break
                    break
                font = _load_latin_font(fname, pt_size)
                n_lines = _estimate_wrapped_lines(txt, w, font, pt_size)
                line_h_in = (pt_size * 1.28) / 72.0
                est_text_h = n_lines * line_h_in + 0.08
                if est_text_h > h * 1.18 and h > 0.25:
                    new_pt = max(8.5, round(pt_size - 1.5, 1))
                    issues.append(
                        AuditIssue(
                            slide_id=slide_id,
                            ca_id=eff_id,
                            severity=LintSeverity.WARNING,
                            category="text_overflow",
                            description=(
                                f"Element '{eff_id}' estimated text height ({est_text_h:.2f} in) "
                                f"exceeds box height ({h:.2f} in) at {pt_size:.1f}pt."
                            ),
                            suggested_patch=SlidePatch(
                                slide_id=slide_id,
                                ca_id=eff_id,
                                op="set_font_size",
                                value=new_pt,
                            ),
                        )
                    )

            if not _is_container_shape(shape, cid, slide_area):
                boxes.append((eff_id, (x1, y1, x2, y2), shape))

        # Pairwise overlap detection among content shapes
        for i in range(len(boxes)):
            id_a, box_a, sh_a = boxes[i]
            area_a = max(1e-6, (box_a[2] - box_a[0]) * (box_a[3] - box_a[1]))
            for j in range(i + 1, len(boxes)):
                id_b, box_b, sh_b = boxes[j]
                area_b = max(1e-6, (box_b[2] - box_b[0]) * (box_b[3] - box_b[1]))
                inter = _overlap_area(box_a, box_b)
                if inter <= 0.02:
                    continue
                min_ratio = inter / min(area_a, area_b)
                # Ignore intentional header banner sitting flush inside a parent card without text collision
                if min_ratio > 0.15:
                    issues.append(
                        AuditIssue(
                            slide_id=slide_id,
                            ca_id=id_b,
                            severity=LintSeverity.ERROR,
                            category="overlap",
                            description=f"Elements '{id_a}' and '{id_b}' overlap by {inter:.2f} sq in ({min_ratio:.0%}).",
                        )
                    )

        # Title & Source footer presence checks on non-cover/divider slides
        if not is_cover_or_divider and ca_ids_on_slide:
            if not any(cid.endswith(".title") for cid in ca_ids_on_slide):
                issues.append(
                    AuditIssue(
                        slide_id=slide_id,
                        severity=LintSeverity.WARNING,
                        category="missing_title",
                        description=f"Slide '{slide_id}' is missing a tagged Action Title ({slide_id}.title).",
                    )
                )
            if not any(cid.endswith(".footer") for cid in ca_ids_on_slide):
                issues.append(
                    AuditIssue(
                        slide_id=slide_id,
                        severity=LintSeverity.WARNING,
                        category="missing_footer",
                        description=f"Slide '{slide_id}' is missing a Source footnote ({slide_id}.footer).",
                    )
                )

    return issues
