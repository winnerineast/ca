"""PowerPoint (.pptx/.ppt) extractor preserving slide text, native chart data, and notesSlides."""

from __future__ import annotations

from pathlib import Path

import opendockit
from pptx import Presentation

from ca.ingest.evidence_store import EvidenceItem


def _extract_chart_table(chart) -> list[list[str]]:
    """Extract categories and series values from a native python-pptx Chart."""
    rows: list[list[str]] = []
    try:
        plot = chart.plots[0]
        categories = [str(c.label) for c in plot.categories]
    except Exception:
        categories = []

    header = ["Category"] + [str(s.name) for s in chart.series]
    rows.append(header)
    n_pts = max([len(categories)] + [len(s.values) for s in chart.series] + [0])
    for idx in range(n_pts):
        cat = categories[idx] if idx < len(categories) else f"Item {idx + 1}"
        vals = [str(s.values[idx]) if idx < len(s.values) else "" for s in chart.series]
        rows.append([cat, *vals])
    return rows


def extract_pptx(file_path: Path, assets_dir: Path | None = None) -> list[EvidenceItem]:
    """Extract PPTX using OpenDocKit plus mandatory python-pptx verification for notes & charts."""
    items: list[EvidenceItem] = []
    source_str = str(file_path)

    # 1. OpenDocKit structured conversion (slide sections, SmartArt, general text)
    try:
        raw_bytes = file_path.read_bytes()
        opts = opendockit.ConvertOptions(include_speaker_notes=True, extract_images=False)
        res = opendockit.convert(raw_bytes, filename=file_path.name, options=opts)
        if res.sections:
            for idx, sec in enumerate(res.sections, start=1):
                txt = (sec.text or "").strip()
                if txt:
                    loc = sec.title.strip() if sec.title else f"Slide {idx} (OpenDocKit)"
                    items.append(
                        EvidenceItem(
                            evidence_id="PENDING",
                            source_file=source_str,
                            source_type="pptx",
                            location=loc,
                            content=txt,
                        )
                    )
        elif (res.text or "").strip():
            items.append(
                EvidenceItem(
                    evidence_id="PENDING",
                    source_file=source_str,
                    source_type="pptx",
                    location="Deck Full Text (OpenDocKit)",
                    content=res.text.strip(),
                )
            )
    except Exception:
        # Legacy .ppt or non-OOXML cases will still fall through gracefully if unreadable by python-pptx
        pass

    # 2. Mandatory python-pptx pass for 100% speaker notes, native tables, and chart data preservation
    if file_path.suffix.lower() == ".pptx":
        prs = Presentation(str(file_path))
        for slide_idx, slide in enumerate(prs.slides, start=1):
            # Speaker Notes check
            notes_text = ""
            if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
                notes_text = slide.notes_slide.notes_text_frame.text.strip()
            if notes_text:
                items.append(
                    EvidenceItem(
                        evidence_id="PENDING",
                        source_file=source_str,
                        source_type="pptx",
                        location=f"Slide {slide_idx} (Speaker Notes)",
                        content=notes_text,
                    )
                )

            # Native charts & native tables
            for shape_idx, shape in enumerate(slide.shapes, start=1):
                if getattr(shape, "has_chart", False):
                    table_rows = _extract_chart_table(shape.chart)
                    chart_title = ""
                    try:
                        if shape.chart.has_title:
                            chart_title = shape.chart.chart_title.text_frame.text.strip()
                    except Exception:
                        pass
                    summary_lines = [" | ".join(r) for r in table_rows]
                    items.append(
                        EvidenceItem(
                            evidence_id="PENDING",
                            source_file=source_str,
                            source_type="pptx",
                            location=f"Slide {slide_idx} (Native Chart {shape_idx})",
                            content=(f"Chart: {chart_title}\n" if chart_title else "") + "\n".join(summary_lines),
                            structured_table=table_rows,
                        )
                    )
                if getattr(shape, "has_table", False):
                    t_rows = [
                        [cell.text.strip() for cell in row.cells]
                        for row in shape.table.rows
                    ]
                    if t_rows:
                        items.append(
                            EvidenceItem(
                                evidence_id="PENDING",
                                source_file=source_str,
                                source_type="pptx",
                                location=f"Slide {slide_idx} (Table {shape_idx})",
                                content="\n".join(" | ".join(r) for r in t_rows),
                                structured_table=t_rows,
                            )
                        )

    return items
