"""Exporter for the 4-file co-source consulting delivery bundle."""

from __future__ import annotations

import shutil
from pathlib import Path

from pptx import Presentation

from ca.delivery.xlsx_databook import build_sources_workbook
from ca.ingest.evidence_store import BM25EvidenceStore
from ca.render.themes import get_theme
from ca.schemas.qa import DeliveryManifest
from ca.schemas.slide_card import SlideCard
from ca.state.store import ProjectStore


def _build_speaker_script_md(cards: list[SlideCard], project_id: str) -> str:
    total_sec = sum(c.speaker_track.timing_sec for c in cards)
    lines = [
        f"# Speaker Script & Delivery Guide — `{project_id}`",
        "",
        f"> **Total Slides**: {len(cards)} | **Estimated Delivery Time**: {total_sec / 60.0:.1f} minutes ({total_sec}s) at 130–150 WPM",
        "",
        "---",
        "",
    ]

    for idx, card in enumerate(cards, start=1):
        st = card.speaker_track
        lines.append(f"## Slide {idx} (`{card.slide_id}`): {card.action_title}")
        lines.append(f"- **Target Pacing**: ~{st.timing_sec}s | **Layout**: `{card.layout_type.value}`")
        if st.opening_hook:
            lines.append(f"- **Opening Hook**: {st.opening_hook}")
        if st.transition_from_prev:
            lines.append(f"- **Transition from Previous**: {st.transition_from_prev}")
        if st.placement_rationales:
            lines.append(f"- **Visual Placement Rationale**: {st.placement_rationales}")
        if st.verbal_elaboration:
            lines.append("")
            lines.append("### Talk Track")
            lines.append(st.verbal_elaboration)
        elif card.key_message:
            lines.append("")
            lines.append("### Key Verbal Points")
            for km in card.key_message:
                lines.append(f"- {km}")
        if st.anticipated_questions:
            lines.append("")
            lines.append("### Anticipated Questions")
            for q in st.anticipated_questions:
                lines.append(f"- {q}")
        lines.append("")
        lines.append("---")
        lines.append("")

    return "\n".join(lines).rstrip() + "\n"


def _build_speaker_script_from_pptx(pptx_path: Path, project_id: str) -> str:
    prs = Presentation(str(pptx_path))
    lines = [
        f"# Speaker Script — `{project_id}`",
        "",
        f"> **Extracted from**: `{pptx_path.name}` ({len(prs.slides)} slides)",
        "",
        "---",
        "",
    ]
    for idx, slide in enumerate(prs.slides, start=1):
        title = slide.shapes.title.text.strip() if slide.shapes.title else f"Slide {idx}"
        notes = ""
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
            notes = slide.notes_slide.notes_text_frame.text.strip()
        lines.append(f"## Slide {idx}: {title}")
        lines.append("")
        lines.append(notes if notes else "_No speaker notes recorded._")
        lines.append("")
        lines.append("---")
        lines.append("")
    return "\n".join(lines).rstrip() + "\n"


def _build_executive_qa_md(
    cards: list[SlideCard],
    project_id: str,
    qa_findings: str | None,
) -> str:
    if qa_findings and qa_findings.strip():
        return qa_findings.strip() + "\n"

    lines = [
        f"# Executive Q&A Stress-Test Guide — `{project_id}`",
        "",
        "> Generated from SlideCard anticipated questions. Run `exec-qa-critic` for full cross-document red-team review.",
        "",
    ]
    any_q = False
    for idx, card in enumerate(cards, start=1):
        qs = card.speaker_track.anticipated_questions
        if not qs:
            continue
        any_q = True
        lines.append(f"## Slide {idx} (`{card.slide_id}`): {card.action_title}")
        for q in qs:
            lines.append(f"- **Challenge**: {q}")
            ev = ", ".join(card.evidence_ids) if card.evidence_ids else "Modeled assumption"
            lines.append(f"  - **Evidence Anchor**: `{ev}`")
        lines.append("")

    if not any_q:
        lines.append("_No anticipated questions supplied yet._")
    return "\n".join(lines).rstrip() + "\n"


def _build_traceability_matrix_md(
    cards: list[SlideCard],
    evidence_store: BM25EvidenceStore,
    project_id: str,
) -> str:
    all_ev = {item.evidence_id: item for item in evidence_store.load_all()}
    lines = [
        f"# Evidence Traceability Matrix — `{project_id}`",
        "",
        "| Slide | Action Title | Key Claims / Metrics | Evidence IDs & Source Locations | Modeled Assumptions |",
        "| :--- | :--- | :--- | :--- | :--- |",
    ]
    for idx, card in enumerate(cards, start=1):
        claims = "; ".join(card.key_message[:2]).replace("|", "\\|") if card.key_message else card.goal.replace("|", "\\|")
        ev_refs: list[str] = []
        for ev_id in card.evidence_ids:
            item = all_ev.get(ev_id)
            if item:
                fname = Path(item.source_file).name
                ev_refs.append(f"`{ev_id}` ({fname}: {item.location})")
            else:
                ev_refs.append(f"`{ev_id}`")
        ev_col = "<br>".join(ev_refs).replace("|", "\\|") if ev_refs else "—"
        assump_col = "; ".join(card.modeled_assumptions).replace("|", "\\|") if card.modeled_assumptions else "—"
        title_clean = card.action_title.replace("|", "\\|")
        lines.append(f"| {idx} (`{card.slide_id}`) | {title_clean} | {claims} | {ev_col} | {assump_col} |")

    return "\n".join(lines).rstrip() + "\n"


def export_delivery_bundle(
    store: ProjectStore,
    pptx_path: str | Path,
    qa_findings: str | None = None,
    output_dir: str | Path | None = None,
) -> DeliveryManifest:
    """Export final .pptx, speaker_script.md, executive_qa.md, and traceability_matrix.md."""
    src_pptx = Path(pptx_path).resolve()
    if not src_pptx.exists():
        raise FileNotFoundError(f"Source PPTX not found: {src_pptx}")

    out_dir = Path(output_dir).resolve() if output_dir else store.deliverables_dir
    out_dir.mkdir(parents=True, exist_ok=True)

    dest_pptx = out_dir / src_pptx.name
    if src_pptx != dest_pptx:
        shutil.copy2(src_pptx, dest_pptx)

    cards = store.load_slide_cards()
    data_model = store.load_data_model()
    state = store.load_state()
    theme_spec = get_theme(state.theme)
    ev_store = BM25EvidenceStore(store.evidence_dir)

    xlsx_path = out_dir / f"{dest_pptx.stem}-sources.xlsx"
    build_sources_workbook(
        cards=cards,
        data_model=data_model,
        evidence_store=ev_store,
        output_path=xlsx_path,
        theme_primary_hex=theme_spec.primary_hex,
    )
    state.latest_xlsx_path = str(xlsx_path)
    store.save_state(state)

    script_path = out_dir / "speaker_script.md"
    if cards:
        script_path.write_text(_build_speaker_script_md(cards, store.project_id), encoding="utf-8")
    else:
        script_path.write_text(_build_speaker_script_from_pptx(dest_pptx, store.project_id), encoding="utf-8")

    qa_path = out_dir / "executive_qa.md"
    qa_path.write_text(_build_executive_qa_md(cards, store.project_id, qa_findings), encoding="utf-8")

    trace_path = out_dir / "traceability_matrix.md"
    trace_path.write_text(_build_traceability_matrix_md(cards, ev_store, store.project_id), encoding="utf-8")

    store.mark_delivered()

    return DeliveryManifest(
        project_id=store.project_id,
        deliverables_dir=str(out_dir),
        pptx_path=str(dest_pptx),
        sources_xlsx_path=str(xlsx_path),
        speaker_script_path=str(script_path),
        executive_qa_path=str(qa_path),
        traceability_matrix_path=str(trace_path),
    )
