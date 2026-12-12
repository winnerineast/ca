"""Tests for ProjectStore hard-stop gates and English ConsultingLinter."""

from __future__ import annotations

from pathlib import Path

import pytest

from ca.schemas import (
    AudienceGranularity,
    ChartSeries,
    LayoutType,
    MECEBranch,
    NativeChartSpec,
    ProjectPhase,
    RequirementBrief,
    ScenarioMode,
    SCQAStructure,
    SlideCard,
    SlideOutlineStub,
    SpeakerTrack,
    StorylineOutline,
    TextCardItem,
    TextCardsSpec,
)
from ca.state import ConsultingLinter, GateLockedError, ProjectStore


def _make_brief(approved: bool = True) -> RequirementBrief:
    return RequirementBrief(
        topic="North America B2B Pricing Turnaround",
        scenario_mode=ScenarioMode.CONSULTING,
        audience_persona="CFO & Commercial VP",
        audience_granularity=AudienceGranularity.CFO,
        decision_ask="Approve 3-tier enterprise pricing migration in Q1",
        duration_minutes=15,
        approved_by_user=approved,
    )


def _make_storyline(approved: bool = True) -> StorylineOutline:
    return StorylineOutline(
        governing_thought="Tiered usage pricing unlocks $14.2M incremental EBITDA within 12 months.",
        scqa=SCQAStructure(
            situation="Enterprise seat growth slowed to 4% YoY.",
            complication="Heavy API users consume 68% of compute without paying overages.",
            question="How do we monetize usage without increasing mid-market churn?",
            answer="Introduce a 3-tier hybrid platform + consumption pricing architecture.",
        ),
        mece_branches=[
            MECEBranch(
                branch_id="B1",
                title="Price Leakage Diagnosis",
                hypothesis="Top 15% accounts capture unpriced compute surplus.",
                economic_drivers=["Realized price per API call", "Compute COGS"],
                required_evidence=["EV-001"],
                decision_impact="Quantifies gross margin expansion pool",
                slide_ids=["s02"],
            )
        ],
        slides=[
            SlideOutlineStub(
                slide_id="s01",
                section="Cover",
                action_title="North America B2B Pricing Turnaround",
                layout_hint="cover",
                is_structural_slide=True,
            ),
            SlideOutlineStub(
                slide_id="s02",
                section="Diagnosis",
                action_title="Enterprise overage leakage erodes 620 bps of gross margin annually",
                evidence_ids=["EV-001"],
                layout_hint="chart_left_insight_right",
            ),
        ],
        approved_by_user=approved,
    )


def test_hard_stop_gates_block_bypass(tmp_path: Path) -> None:
    store = ProjectStore(tmp_path, "pricing-turnaround")
    state = store.init_project("Pricing Turnaround")
    assert state.phase == ProjectPhase.INTAKE

    # Unapproved brief cannot unlock storyline
    store.save_brief(_make_brief(approved=False))
    with pytest.raises(GateLockedError, match="Hard Stop 1"):
        store.save_storyline(_make_storyline(approved=True))

    # Approve Hard Stop 1 -> brief locked
    state = store.save_brief(_make_brief(approved=True))
    assert state.phase == ProjectPhase.BRIEF_LOCKED

    # Unapproved storyline blocks Slide Cards & rendering
    store.save_storyline(_make_storyline(approved=False))
    with pytest.raises(GateLockedError, match="Hard Stop 2"):
        store.save_slide_cards([])
    with pytest.raises(GateLockedError, match="Hard Stop 2"):
        store.require_gates_for_render()

    # Approve Hard Stop 2 -> storyline locked -> render gate open
    state = store.save_storyline(_make_storyline(approved=True))
    assert state.phase == ProjectPhase.STORYLINE_LOCKED
    unlocked = store.require_gates_for_render()
    assert unlocked.gates["storyline"].approved is True


def test_fast_lane_allows_direct_markdown_flow(tmp_path: Path) -> None:
    store = ProjectStore(tmp_path, "md-fast-lane")
    store.init_project("Markdown Course", fast_lane_mode=True)
    state = store.require_gates_for_render(fast_lane=True)
    assert state.fast_lane_mode is True


def test_linter_rejects_generic_titles_and_ungrounded_numbers() -> None:
    linter = ConsultingLinter()
    bad_storyline = StorylineOutline(
        governing_thought="Pricing reform grows margin.",
        slides=[
            SlideOutlineStub(
                slide_id="s01",
                section="Intro",
                action_title="Market Analysis",
                layout_hint="executive_summary",
            )
        ],
    )
    report = linter.lint_storyline(bad_storyline)
    assert report.passed is False
    assert any(i.code == "GENERIC_TITLE" for i in report.issues)
    assert report.ghost_deck_narrative == ["1. [s01] Market Analysis"]

    cards = [
        SlideCard(
            slide_id="s02",
            goal="Show revenue growth",
            action_title="Tiered pricing lifts recurring revenue by 18% across enterprise cohorts",
            key_message=["ARR rises from $42M to $49.6M in Year 1"],
            evidence_ids=[],  # Missing EV-xxx and modeled_assumptions
            layout_type=LayoutType.CHART_LEFT_INSIGHT_RIGHT,
            visual_spec=NativeChartSpec(
                categories=["FY25", "FY26E"],
                series=[ChartSeries(name="ARR ($M)", values=[42.0, 49.6])],
            ),
            speaker_track=SpeakerTrack(
                verbal_elaboration=" ".join(["word"] * 220),
                timing_sec=60,  # 220 WPM -> triggers SPEAKER_PACING_FAST
            ),
        ),
        SlideCard(
            slide_id="s03",
            goal="Show second chart",
            action_title="Mid-market expansion adds $6.2M net new bookings in Q4",
            evidence_ids=["EV-002"],
            layout_type=LayoutType.CHART_LEFT_INSIGHT_RIGHT,
            visual_spec=TextCardsSpec(cards=[TextCardItem(heading="Key Point", bullets=["$6.2M lift"])]),
        ),
        SlideCard(
            slide_id="s04",
            goal="Show third chart",
            action_title="Retention stabilizes above 94% following onboarding automation",
            evidence_ids=["EV-003"],
            layout_type=LayoutType.CHART_LEFT_INSIGHT_RIGHT,
            visual_spec=TextCardsSpec(cards=[TextCardItem(heading="Retention", bullets=["94% NRR"])]),
        ),
    ]

    card_report = linter.lint_slide_cards(cards, _make_brief(approved=True))
    assert card_report.passed is False
    codes = {i.code for i in card_report.issues}
    assert "UNVERIFIED_NUMBER" in codes
    assert "LAYOUT_FATIGUE" in codes
    assert "SPEAKER_PACING_FAST" in codes
    assert len(card_report.ghost_deck_narrative) == 3
