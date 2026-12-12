"""Tests for OOXML integrity validation, geometry audit, PowerPoint COM preview, and delivery export."""

from __future__ import annotations

from pathlib import Path

from PIL import Image
from pptx import Presentation
from pptx.util import Inches

from ca.delivery import export_delivery_bundle
from ca.ingest.evidence_store import BM25EvidenceStore, EvidenceItem
from ca.qa import audit_pptx_geometry, render_previews, validate_ooxml_package
from ca.qa.preview_renderer import _list_powerpnt_pids
from ca.render import render_deck
from ca.render.ooxml_utils import set_ca_id, style_textbox
from ca.schemas import (
    LayoutType,
    RequirementBrief,
    SlideCard,
    SpeakerTrack,
    TextCardItem,
    TextCardsSpec,
)
from ca.state import ProjectStore


def _make_clean_cards() -> list[SlideCard]:
    return [
        SlideCard(
            slide_id="s01",
            kicker="STRATEGY",
            goal="Cover",
            action_title="Cloud Margin Expansion Plan",
            layout_type=LayoutType.COVER,
            visual_spec=TextCardsSpec(subtitle="Executive Review"),
            speaker_track=SpeakerTrack(opening_hook="Welcome everyone.", timing_sec=30),
        ),
        SlideCard(
            slide_id="s02",
            kicker="FINDINGS",
            goal="Core conclusion",
            action_title="Database right-sizing cuts cloud COGS by $3.4M annually",
            evidence_ids=["EV-001"],
            layout_type=LayoutType.EXECUTIVE_SUMMARY,
            key_message=["Reserved capacity cuts compute spend by 24%."],
            visual_spec=TextCardsSpec(
                cards=[
                    TextCardItem(heading="1. Compute", bullets=["Save $2.1M via 3-year reservations"]),
                    TextCardItem(heading="2. Storage", bullets=["Archive cold logs to save $1.3M"]),
                ]
            ),
            speaker_track=SpeakerTrack(
                transition_from_prev="Moving to our core levers.",
                placement_rationales="Two cards highlight compute vs. storage savings.",
                verbal_elaboration="Together these deliver $3.4M annualized COGS savings.",
                timing_sec=60,
                anticipated_questions=["What is the engineering migration effort?"],
            ),
        ),
    ]


def test_geometry_audit_detects_overlap_and_overflow(tmp_path: Path) -> None:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    # Two intentionally overlapping textboxes + small height causing Latin text overflow
    tb1 = slide.shapes.add_textbox(Inches(1.0), Inches(2.0), Inches(4.0), Inches(1.5))
    set_ca_id(tb1, "s01.box.a")
    style_textbox(tb1, "Primary analytics narrative block.")

    tb2 = slide.shapes.add_textbox(Inches(2.0), Inches(2.2), Inches(2.2), Inches(0.4))
    set_ca_id(tb2, "s01.box.b")
    style_textbox(
        tb2,
        " ".join(["overflow"] * 30),
        font_size_pt=14.0,
    )

    bad_path = tmp_path / "broken_layout.pptx"
    prs.save(str(bad_path))

    ok, errs = validate_ooxml_package(bad_path)
    assert ok is True and errs == []

    issues = audit_pptx_geometry(bad_path)
    categories = {i.category for i in issues}
    assert "overlap" in categories
    assert "text_overflow" in categories
    assert "missing_title" in categories
    assert "missing_footer" in categories


def test_ooxml_validation_preview_com_and_export_bundle(tmp_path: Path) -> None:
    store = ProjectStore(tmp_path, "cloud-cogs")
    store.init_project("Cloud Margin Expansion", fast_lane_mode=True)

    ev_store = BM25EvidenceStore(store.evidence_dir)
    ev_store.add_items(
        [
            EvidenceItem(
                evidence_id="PENDING",
                source_file="aws_bill.xlsx",
                source_type="xlsx",
                location="Sheet 'Summary'",
                content="Compute savings $2.1M; storage cold-tiering savings $1.3M.",
            )
        ]
    )

    cards = _make_clean_cards()
    store.save_slide_cards(cards, fast_lane=True)
    brief = RequirementBrief(
        topic="Cloud Margin Expansion",
        audience_persona="CTO & CFO",
        decision_ask="Approve Q1 infrastructure migration",
        approved_by_user=True,
    )
    store.save_brief(brief, fast_lane=True)

    deck_path, _ = render_deck(
        cards=cards,
        output_path=tmp_path / "cloud_deck.pptx",
        brief=brief,
        evidence_store=ev_store,
    )

    ok, errs = validate_ooxml_package(deck_path)
    assert ok is True, errs

    geom_issues = audit_pptx_geometry(deck_path)
    assert not any(i.category in {"overlap", "clipping"} for i in geom_issues)

    pids_before = _list_powerpnt_pids()
    pngs, contact_sheet, backend = render_previews(deck_path, store.previews_dir)
    pids_after = _list_powerpnt_pids()

    assert backend in {"powerpoint_com", "libreoffice_pypdfium2"}
    assert len(pngs) == 2
    assert contact_sheet is not None and Path(contact_sheet).exists()
    with Image.open(pngs[0]) as im:
        assert im.width >= 1280 and im.height >= 720
    # Ensure no orphaned PowerPoint processes were leaked
    assert not (pids_after - pids_before)

    manifest = export_delivery_bundle(
        store=store,
        pptx_path=deck_path,
        qa_findings="# Executive Q&A\n\n## Slide 2\n- **Challenge**: Zero-downtime cutover risk?\n",
    )
    assert Path(manifest.pptx_path).exists()
    assert Path(manifest.speaker_script_path).exists()
    assert Path(manifest.executive_qa_path).exists()
    assert Path(manifest.traceability_matrix_path).exists()
    assert "EV-001" in Path(manifest.traceability_matrix_path).read_text(encoding="utf-8")
