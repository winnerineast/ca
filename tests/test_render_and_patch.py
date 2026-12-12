"""Tests for MBB master, PEI L3 native OOXML rendering, and atomic JSON Patch."""

from __future__ import annotations

from pathlib import Path

from pptx import Presentation

from ca.ingest.evidence_store import BM25EvidenceStore, EvidenceItem
from ca.render import apply_slide_patches, inspect_template, render_deck
from ca.render.ooxml_utils import find_shape_by_ca_id, get_ca_id
from ca.schemas import (
    ChartSeries,
    DiagramNode,
    FrameworkDiagramSpec,
    KPIGridSpec,
    KPIMetric,
    LayoutType,
    NativeChartSpec,
    NativeTableSpec,
    RequirementBrief,
    SlideCard,
    SlidePatch,
    SpeakerTrack,
    TextCardItem,
    TextCardsSpec,
)
from ca.templates.build_mbb_master import build_mbb_master


def _sample_cards() -> list[SlideCard]:
    return [
        SlideCard(
            slide_id="s01",
            kicker="COMMERCIAL STRATEGY",
            goal="Introduce pricing transformation deck",
            action_title="Enterprise Hybrid Pricing Unlocks $14.2M EBITDA",
            layout_type=LayoutType.COVER,
            visual_spec=TextCardsSpec(subtitle="Board Decision Memo | Q1 2027 Rollout"),
            speaker_track=SpeakerTrack(opening_hook="Today we align on pricing reform.", timing_sec=30),
        ),
        SlideCard(
            slide_id="s02",
            kicker="EXECUTIVE SUMMARY",
            goal="Synthesize three strategic pillars",
            action_title="Three commercial levers close the $14.2M margin gap within four quarters",
            evidence_ids=["EV-001"],
            layout_type=LayoutType.EXECUTIVE_SUMMARY,
            visual_spec=TextCardsSpec(
                cards=[
                    TextCardItem(heading="1. Metered Overage", bullets=["Monetize top 15% API burst traffic"]),
                    TextCardItem(heading="2. Tier Simplification", bullets=["Consolidate 7 legacy SKUs into 3 tiers"]),
                    TextCardItem(heading="3. Renewal Guardrails", bullets=["Cap discount authority below 10%"]),
                ]
            ),
            speaker_track=SpeakerTrack(
                transition_from_prev="Let us start with the overall value bridge.",
                verbal_elaboration="Three levers collectively deliver $14.2M run-rate EBITDA.",
                timing_sec=60,
            ),
        ),
        SlideCard(
            slide_id="s03",
            kicker="PROFIT BRIDGE",
            goal="Show waterfall EBITDA bridge",
            action_title="Usage overages and tier migration add $14.2M net EBITDA after retention costs",
            evidence_ids=["EV-001"],
            layout_type=LayoutType.CHART_LEFT_INSIGHT_RIGHT,
            visual_spec=NativeChartSpec(
                chart_type="waterfall",
                title="FY27 EBITDA Bridge ($M)",
                categories=["FY26 Base", "Overage Capture", "Tier Uplift", "Churn Offset", "FY27 Target"],
                series=[ChartSeries(name="Bridge", values=[24.0, 9.5, 6.2, -1.5, 38.2])],
                takeaway_headline="Net +59% EBITDA Expansion",
                takeaway_bullets=[
                    "Overage capture drives 67% of gross uplift ($9.5M).",
                    "Retention investments limit churn drag to -$1.5M.",
                ],
            ),
            speaker_track=SpeakerTrack(
                placement_rationales="Walk left-to-right from $24.0M base to $38.2M target.",
                timing_sec=75,
            ),
        ),
        SlideCard(
            slide_id="s04",
            kicker="TIER ECONOMICS",
            goal="Compare new tier structure",
            action_title="New three-tier packaging expands Enterprise ARPU by 28% with clear usage caps",
            evidence_ids=["EV-001"],
            layout_type=LayoutType.TABLE_ANALYSIS,
            key_message=["Enterprise ACV increases from $94k to $120k with 5M included API calls."],
            visual_spec=NativeTableSpec(
                headers=["Tier", "Annual Price", "Included Calls", "Target Margin"],
                rows=[
                    ["Growth", "$36,000", "500K / mo", "74%"],
                    ["Scale", "$72,000", "2.0M / mo", "78%"],
                    ["Enterprise", "$120,000", "5.0M / mo", "82%"],
                ],
                highlight_last_row=True,
            ),
            speaker_track=SpeakerTrack(timing_sec=60),
        ),
        SlideCard(
            slide_id="s05",
            kicker="BASELINE METRICS",
            goal="Highlight KPI scoreboard",
            action_title="Compute concentration among top decile accounts drives immediate monetization urgency",
            evidence_ids=["EV-001"],
            layout_type=LayoutType.KPI_DASHBOARD,
            visual_spec=KPIGridSpec(
                metrics=[
                    KPIMetric(label="Unbilled Compute", value="68%", delta="+19 pts YoY", is_positive=False),
                    KPIMetric(label="Gross Margin", value="67.8%", delta="-420 bps", is_positive=False),
                    KPIMetric(label="Target NRR", value="114%", delta="+6 pts", is_positive=True),
                ],
                synthesis_bullets=["Without pricing reform, infrastructure COGS will compress margin below 65%."],
            ),
        ),
        SlideCard(
            slide_id="s06",
            kicker="PRIORITIZATION MATRIX",
            goal="Map rollout initiatives on 2x2 matrix",
            action_title="Prioritizing API metering and Enterprise migration captures 80% of value in Q1",
            evidence_ids=["EV-001"],
            layout_type=LayoutType.FRAMEWORK_DIAGRAM,
            visual_spec=FrameworkDiagramSpec(
                diagram_type="matrix_2x2",
                x_axis_label="Implementation Effort ->",
                y_axis_label="EBITDA Impact",
                nodes=[
                    DiagramNode(title="Automated Billing Alerts", body="Low effort, steady churn prevention", tag="Q2"),
                    DiagramNode(title="API Overage Metering", body="High impact, fast billing hook", tag="Q1 Priority"),
                    DiagramNode(title="Legacy SKU Sunset", body="Medium effort, contract cleanup", tag="Q3"),
                    DiagramNode(title="Custom SLA Add-ons", body="High touch enterprise upsell", tag="Q2"),
                ],
            ),
        ),
    ]


def test_build_mbb_master_and_render_pei_l3_and_patch(tmp_path: Path) -> None:
    master_path = build_mbb_master(tmp_path / "mbb_test.pptx")
    profile = inspect_template(master_path)
    assert round(profile.slide_width_in, 2) == 13.33
    assert profile.major_font == "Segoe UI"

    ev_store = BM25EvidenceStore(tmp_path / "evidence")
    ev_store.add_items(
        [
            EvidenceItem(
                evidence_id="PENDING",
                source_file="cfo_memo.xlsx",
                source_type="xlsx",
                location="Sheet 'P&L'",
                content="Enterprise compute overage leakage is 68% and EBITDA opportunity is $14.2M.",
            )
        ]
    )

    brief = RequirementBrief(
        topic="Enterprise Hybrid Pricing",
        audience_persona="Board of Directors",
        decision_ask="Approve Q1 launch",
        approved_by_user=True,
    )

    out_pptx, elem_map = render_deck(
        cards=_sample_cards(),
        output_path=tmp_path / "deck.pptx",
        brief=brief,
        template_path=master_path,
        evidence_store=ev_store,
    )
    assert out_pptx.exists()
    assert len(elem_map) == 6

    prs = Presentation(str(out_pptx))
    assert len(prs.slides) == 6

    # Slide 3 must contain a real embedded-Excel c:chart + source footer + speaker notes
    s3 = prs.slides[2]
    chart_shape = find_shape_by_ca_id(s3, "s03.chart.0")
    assert chart_shape is not None and chart_shape.has_chart
    assert len(chart_shape.chart.series) == 4  # waterfall decomposed series
    assert list(chart_shape.chart.series[3].values)[0] == 24.0
    assert "Walk left-to-right" in s3.notes_slide.notes_text_frame.text

    footer_shape = find_shape_by_ca_id(s3, "s03.footer")
    assert footer_shape is not None
    assert "EV-001" in footer_shape.text_frame.text

    # Slide 4 must contain native table
    s4 = prs.slides[3]
    tbl_shape = find_shape_by_ca_id(s4, "s04.table.0")
    assert tbl_shape is not None and tbl_shape.has_table
    assert tbl_shape.table.cell(3, 1).text == "$120,000"

    # Record sibling element position on Slide 3 before patching
    insight_bg_before = find_shape_by_ca_id(s3, "s03.insight.bg")
    assert insight_bg_before is not None
    orig_left, orig_top = insight_bg_before.left, insight_bg_before.top

    # Apply atomic JSON Patches across title, table cell, chart data, and speaker notes
    patches = [
        SlidePatch(
            slide_id="s03",
            ca_id="s03.title",
            op="set_text",
            value="Usage overages lift FY27 EBITDA to $39.0M net of retention costs",
        ),
        SlidePatch(
            slide_id="s04",
            ca_id="s04.table.0",
            op="update_table_cell",
            value={"row": 3, "col": 1, "text": "$125,000"},
        ),
        SlidePatch(
            slide_id="s03",
            ca_id="s03.chart.0",
            op="update_chart_series",
            value={"series_name": "Total", "values": [24.0, 0.0, 0.0, 0.0, 39.0]},
        ),
        SlidePatch(
            slide_id="s03",
            op="update_notes",
            value="Updated executive talking points for $39.0M EBITDA target.",
        ),
    ]
    patched_path, backup_path, log = apply_slide_patches(
        out_pptx,
        patches,
        backup_dir=tmp_path / "backups",
    )
    assert backup_path is not None and backup_path.exists()
    assert len(log) == 4

    prs_after = Presentation(str(patched_path))
    s3_after = prs_after.slides[2]
    assert "$39.0M" in find_shape_by_ca_id(s3_after, "s03.title").text_frame.text
    assert list(find_shape_by_ca_id(s3_after, "s03.chart.0").chart.series[3].values)[-1] == 39.0
    assert "Updated executive talking points" in s3_after.notes_slide.notes_text_frame.text

    # Sibling element coordinates must remain completely untouched
    insight_bg_after = find_shape_by_ca_id(s3_after, "s03.insight.bg")
    assert (insight_bg_after.left, insight_bg_after.top) == (orig_left, orig_top)
    assert find_shape_by_ca_id(prs_after.slides[3], "s04.table.0").table.cell(3, 1).text == "$125,000"
    assert get_ca_id(find_shape_by_ca_id(s3_after, "s03.footer")) == "s03.footer"
