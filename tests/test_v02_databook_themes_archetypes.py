"""Tests for v0.2 zero-fabrication DataModel, paired -sources.xlsx, 7 themes, and 14 OOXML archetypes."""

from __future__ import annotations

from pathlib import Path

import openpyxl
from pptx import Presentation

from ca.delivery import build_sources_workbook
from ca.ingest.evidence_store import BM25EvidenceStore, EvidenceItem
from ca.qa import audit_pptx_geometry, render_previews, validate_ooxml_package
from ca.render import THEMES, get_theme, render_deck
from ca.render.ooxml_utils import find_shape_by_ca_id
from ca.schemas import (
    BarTableRow,
    BarTableSpec,
    CalcSpec,
    CalculationBridgeSpec,
    CaseExampleSpec,
    DataModelBundle,
    DataPoint,
    DataRequirement,
    DonutGridSpec,
    DonutItem,
    DumbbellRow,
    DumbbellSpec,
    EngagementMode,
    EquationTerm,
    EstimateModelSpec,
    FromToRow,
    FromToSpec,
    HarveyRow,
    HarveyTableSpec,
    HeatmapRow,
    HeatmapSpec,
    InitiativeActionRow,
    InitiativeOnePagerSpec,
    IssueTreeNode,
    IssueTreeSpec,
    LayoutType,
    LeverItem,
    MarimekkoColumn,
    MarimekkoSpec,
    NumberedLeversSpec,
    RequirementBrief,
    SensitivityDriver,
    SlideCard,
    SourceTier,
    SpeakerTrack,
    TextCardsSpec,
    ThemeName,
    TimelineBar,
    TimelineRoadmapSpec,
)
from ca.state import ConsultingLinter


def test_data_model_linter_and_conclusion_variety() -> None:
    linter = ConsultingLinter()
    bundle = DataModelBundle(
        data_points=[
            DataPoint(
                dp_id="DP-001",
                label="FY26 EBITDA",
                value=24.0,
                unit="$M",
                source_tier=SourceTier.T1,
                excerpt="FY26 EBITDA was $24.0M",
                used_in="s02",
            ),
            DataPoint(
                dp_id="DP-002",
                label="FY27 Target",
                derived_from=["DP-MISSING"],
                calc=CalcSpec(op="sum", args=["DP-001", "DP-MISSING"]),
                used_in="s02",
            ),
            DataPoint(
                dp_id="DP-003",
                label="Competitor Churn",
                value="?",
                placeholder=True,
                placeholder_label="Competitor annual churn %",
                used_in="s03",
            ),
            DataPoint(
                dp_id="DP-004",
                label="Blog Stat",
                value=45.0,
                source_tier=SourceTier.T4,
                source_name="Random Blog",
                used_in="s03",
            ),
        ],
        data_requirements=[
            DataRequirement(
                req_id="REQ-001",
                slide_id="s03",
                description="Competitor churn benchmark",
                candidate_sources=["Gartner report", "SEC 10-K"],
            )
        ],
    )
    report = linter.lint_data_model(bundle, engagement_mode=EngagementMode.DECK_DETAILED)
    assert report.passed is False
    codes = {i.code for i in report.issues}
    assert "BROKEN_FORMULA_REF" in codes
    assert "OPEN_PLACEHOLDER" in codes
    assert "T4_SOURCE_DISALLOWED" in codes
    assert "OPEN_DATA_REQUIREMENT" in codes

    # Skeleton mode allows '?' without warnings
    skel_report = linter.lint_data_model(
        DataModelBundle(data_points=[bundle.data_points[2]]),
        engagement_mode=EngagementMode.DECK_FLOW,
    )
    assert skel_report.passed is True
    assert all(i.severity.value == "info" for i in skel_report.issues)


def test_paired_sources_xlsx_live_formulas_and_missing_rows(tmp_path: Path) -> None:
    ev_store = BM25EvidenceStore(tmp_path / "evidence")
    ev_store.add_items(
        [
            EvidenceItem(
                evidence_id="PENDING",
                source_file="10k_filing.pdf",
                source_type="pdf",
                location="Page 14",
                content="FY25 revenue $40M; FY26 revenue $50M.",
            )
        ]
    )

    data_model = DataModelBundle(
        data_points=[
            DataPoint(
                dp_id="DP-1",
                label="FY25 Revenue",
                value=40.0,
                unit="$M",
                period="FY25",
                evidence_id="EV-001",
                source_name="Acme 10-K",
                source_type="filing",
                source_tier=SourceTier.T1,
                url="https://sec.gov/example-10k",
                excerpt="FY25 total revenue reached $40.0 million.",
                locator="Item 7, p. 14",
                accessed="2026-12-01",
                used_in="s02",
            ),
            DataPoint(
                dp_id="DP-2",
                label="FY26 Revenue",
                value=50.0,
                unit="$M",
                period="FY26",
                evidence_id="EV-001",
                source_name="Acme 10-K",
                source_type="filing",
                source_tier=SourceTier.T1,
                url="https://sec.gov/example-10k",
                excerpt="FY26 total revenue reached $50.0 million.",
                locator="Item 7, p. 14",
                accessed="2026-12-01",
                used_in="s02",
            ),
            DataPoint(
                dp_id="DP-3",
                label="YoY Revenue Growth",
                unit="%",
                period="FY25-FY26",
                derived_from=["DP-1", "DP-2"],
                formula="(FY26 - FY25) / FY25",
                calc=CalcSpec(op="pct_change", args=["DP-1", "DP-2"]),
                used_in="s02",
            ),
            DataPoint(
                dp_id="DP-4",
                label="Peer Retention Rate",
                value="?",
                placeholder=True,
                placeholder_label="Peer NRR",
                unit="%",
                used_in="s03",
            ),
        ],
        data_requirements=[
            DataRequirement(
                req_id="REQ-1",
                slide_id="s03",
                description="Peer NRR benchmark from public SaaS filings",
                unit="%",
                candidate_sources=["Bessemer Cloud Index"],
            )
        ],
    )

    cards = [
        SlideCard(
            slide_id="s01",
            goal="Cover",
            action_title="Growth Review",
            layout_type=LayoutType.COVER,
            visual_spec=TextCardsSpec(subtitle="Board Deck"),
        ),
        SlideCard(
            slide_id="s02",
            goal="Show revenue acceleration",
            action_title="Revenue grew 25% YoY from $40M to $50M in FY26",
            data_point_ids=["DP-1", "DP-2", "DP-3"],
            layout_type=LayoutType.NUMBERED_LEVERS,
            visual_spec=NumberedLeversSpec(
                items=[LeverItem(code="1a", title="Core Expansion", description="Enterprise seats", impact="+$10M")],
                total_value="$50M",
            ),
        ),
        SlideCard(
            slide_id="s03",
            goal="Benchmark retention",
            action_title="Net retention exceeds peer benchmark pending final peer verification",
            data_point_ids=["DP-4"],
            has_placeholders=True,
            layout_type=LayoutType.FROM_TO,
            visual_spec=FromToSpec(
                rows=[
                    FromToRow(dimension="NRR", from_state="104%", to_state="? (Target)"),
                    FromToRow(dimension="Pricing", from_state="Flat", to_state="Hybrid"),
                ]
            ),
        ),
    ]

    xlsx_path = build_sources_workbook(
        cards=cards,
        data_model=data_model,
        evidence_store=ev_store,
        output_path=tmp_path / "demo-sources.xlsx",
        theme_primary_hex="1E3A5F",
    )
    assert xlsx_path.exists()

    wb = openpyxl.load_workbook(xlsx_path, data_only=False)
    assert "Index" in wb.sheetnames
    assert "Calculations" in wb.sheetnames
    assert "p2 (s02)" in wb.sheetnames
    assert "p3 (s03)" in wb.sheetnames

    # Live formula assertions in Index & Calculations
    idx_ws = wb["Index"]
    assert str(idx_ws["E4"].value).startswith("=SUM(")

    calc_ws = wb["Calculations"]
    calc_formulas = [calc_ws.cell(row=r, column=3).value for r in range(2, calc_ws.max_row + 1)]
    assert any(isinstance(v, str) and v.startswith("=IF(") and "/" in v for v in calc_formulas)

    # Slide 2 links back to Calculations & preserves clickable URL
    s2_ws = wb["p2 (s02)"]
    assert any(
        isinstance(s2_ws.cell(row=r, column=2).value, str) and "Calculations!C" in s2_ws.cell(row=r, column=2).value
        for r in range(5, s2_ws.max_row + 1)
    )
    assert s2_ws.cell(row=5, column=9).hyperlink is not None

    # Slide 3 contains explicit MISSING (?) rows
    s3_ws = wb["p3 (s03)"]
    s3_vals = [s3_ws.cell(row=r, column=2).value for r in range(5, s3_ws.max_row + 1)]
    assert "?" in s3_vals
    assert "MISSING (?)" in s3_vals
    wb.close()


def test_seven_themes_and_14_empirical_archetypes_render_cleanly(tmp_path: Path) -> None:
    assert set(THEMES.keys()) == {"navy", "crimson", "forest", "mono", "vivid", "slate", "terracotta"}
    assert get_theme("vivid").primary_hex == "#1E1B4B"

    cards = [
        SlideCard(
            slide_id="s01",
            goal="Cover",
            action_title="Empirical Consulting Archetype Showcase",
            layout_type=LayoutType.COVER,
            visual_spec=TextCardsSpec(subtitle="All 14 v0.2 Exhibits + Placeholder Sticker"),
            speaker_track=SpeakerTrack(timing_sec=20),
        ),
        SlideCard(
            slide_id="s02",
            goal="Harvey evaluation",
            action_title="Option A leads across four readiness criteria with lower rollout risk",
            evidence_ids=["EV-001"],
            layout_type=LayoutType.HARVEY_BALL_TABLE,
            visual_spec=HarveyTableSpec(
                criteria_headers=["Speed", "Margin", "UX"],
                metric_header="EBITDA",
                rows=[
                    HarveyRow(label="Option A", ratings=[4, 4, 3], metric_value="$14.2M", verdict="Recommended", status="pass", highlight=True),
                    HarveyRow(label="Option B", ratings=[2, 3, 2], metric_value="$8.1M", verdict="Watch", status="watch"),
                ],
            ),
        ),
        SlideCard(
            slide_id="s03",
            goal="Heatmap scorecard",
            action_title="North region outperforms median across conversion and retention metrics",
            evidence_ids=["EV-001"],
            layout_type=LayoutType.HEATMAP,
            visual_spec=HeatmapSpec(
                headers=["Growth %", "NRR %", "CAC ($k)"],
                low_is_better_cols=[2],
                rows=[
                    HeatmapRow(label="Median", values=[12.0, 108.0, 18.0], is_benchmark=True, verdict_note="Peer baseline"),
                    HeatmapRow(label="North", values=[24.0, 118.0, 12.0], highlight=True, verdict_note="Top quartile"),
                    HeatmapRow(label="South", values=[9.0, 102.0, 22.0], verdict_note="Needs overhaul"),
                ],
            ),
        ),
        SlideCard(
            slide_id="s04",
            goal="Bar-table comparison",
            action_title="Enterprise segment combines highest ACV with fastest payback",
            evidence_ids=["EV-001"],
            layout_type=LayoutType.BAR_TABLE,
            visual_spec=BarTableSpec(
                measure_headers=["ACV ($k)", "Margin %"],
                rows=[
                    BarTableRow(label="Enterprise", values=[120.0, 82.0], display_values=["$120k", "82%"], note="Core focus", highlight=True),
                    BarTableRow(label="Mid-Market", values=[48.0, 74.0], display_values=["$48k", "74%"], note="Self-serve"),
                ],
            ),
        ),
        SlideCard(
            slide_id="s05",
            goal="Dumbbell gap",
            action_title="Onboarding automation narrows onboarding time gap across all cohorts",
            evidence_ids=["EV-001"],
            layout_type=LayoutType.DUMBBELL,
            visual_spec=DumbbellSpec(
                series_names=("Current Days", "Target Days"),
                unit="days",
                rows=[
                    DumbbellRow(label="Enterprise", from_val=45, to_val=18, change_display="-27d", highlight=True),
                    DumbbellRow(label="Mid-Market", from_val=21, to_val=7, change_display="-14d"),
                ],
            ),
        ),
        SlideCard(
            slide_id="s06",
            goal="Marimekko market split",
            action_title="Cloud platform tier captures 62% of the $12B enterprise profit pool",
            evidence_ids=["EV-001"],
            layout_type=LayoutType.MARIMEKKO,
            visual_spec=MarimekkoSpec(
                row_labels=["Core", "AI Add-on"],
                width_label="TAM ($B)",
                columns=[
                    MarimekkoColumn(label="Enterprise ($7B)", width_value=7.0, segment_shares=[55, 45], highlight_rows=[1]),
                    MarimekkoColumn(label="Mid-Market ($5B)", width_value=5.0, segment_shares=[75, 25]),
                ],
                takeaway_bullets=["AI add-on represents fastest growing profit pool."],
            ),
        ),
        SlideCard(
            slide_id="s07",
            goal="Donut grid",
            action_title="Two product lines contribute over 70% of recurring gross profit",
            evidence_ids=["EV-001"],
            layout_type=LayoutType.DONUT_GRID,
            visual_spec=DonutGridSpec(
                items=[
                    DonutItem(label="API Platform", share_pct=68.0, drivers=["Driven by top 15% cohorts"], emphasis=True),
                    DonutItem(label="Support SLA", share_pct=32.0, drivers=["Steady enterprise attach"]),
                ]
            ),
        ),
        SlideCard(
            slide_id="s08",
            goal="From-To transformation",
            action_title="Commercial operating model shifts from seat discounting to metered value",
            evidence_ids=["EV-001"],
            layout_type=LayoutType.FROM_TO,
            visual_spec=FromToSpec(
                rows=[
                    FromToRow(dimension="Pricing", from_state="Unlimited seats", to_state="Hybrid + metered calls", impact_note="+$9.5M"),
                    FromToRow(dimension="Governance", from_state="Ad-hoc 25% discounts", to_state="VP-gated <10% cap", impact_note="+$4.7M"),
                ]
            ),
        ),
        SlideCard(
            slide_id="s09",
            goal="Issue tree",
            action_title="EBITDA upside decomposes into three mutually exclusive pricing levers",
            evidence_ids=["EV-001"],
            layout_type=LayoutType.ISSUE_TREE,
            visual_spec=IssueTreeSpec(
                mece_note="MECE decomposition across price realization, volume mix, and unit COGS.",
                root=IssueTreeNode(
                    label="EBITDA Uplift",
                    value="+$14.2M",
                    children=[
                        IssueTreeNode(label="Price Realization", value="+$9.5M", highlight=True),
                        IssueTreeNode(label="Tier Mix", value="+$6.2M"),
                        IssueTreeNode(label="Retention Offset", value="-$1.5M"),
                    ],
                ),
            ),
        ),
        SlideCard(
            slide_id="s10",
            goal="Calculation bridge",
            action_title="Metered overage math yields $9.5M annualized contribution at 75% realization",
            evidence_ids=["EV-001"],
            layout_type=LayoutType.CALCULATION_BRIDGE,
            visual_spec=CalculationBridgeSpec(
                terms=[
                    EquationTerm(label="Excess Calls", value="12.7B"),
                    EquationTerm(label="Rate / 1M", value="$1,000", op="x"),
                    EquationTerm(label="Realization", value="75%", op="x"),
                    EquationTerm(label="Net Uplift", value="$9.5M", op="=", is_result=True),
                ],
                assumptions=["Assumes 25% customer tier optimization prior to overage billing."],
            ),
        ),
        SlideCard(
            slide_id="s11",
            goal="Tornado sensitivity",
            action_title="Overage realization rate drives widest swing in net EBITDA outcome",
            evidence_ids=["EV-001"],
            layout_type=LayoutType.ESTIMATE_MODEL,
            visual_spec=EstimateModelSpec(
                base_value=14.2,
                result_label="Net EBITDA",
                unit="$M",
                drivers=[
                    SensitivityDriver(label="Realization %", base_display="75%", basis="Pilot cohort", low_impact=10.5, high_impact=17.8),
                    SensitivityDriver(label="Churn Drag", base_display="-$1.5M", basis="Historical NRR", low_impact=12.4, high_impact=15.0),
                ],
            ),
        ),
        SlideCard(
            slide_id="s12",
            goal="Case example",
            action_title="Comparable SaaS rollout achieved 18% ARPU expansion in two quarters",
            evidence_ids=["EV-001"],
            layout_type=LayoutType.CASE_EXAMPLE,
            visual_spec=CaseExampleSpec(
                subject="Peer Cloud Infrastructure Vendor",
                situation=["Legacy flat pricing eroded gross margin by 380 bps."],
                approach=["Introduced 3-tier packaging with 80% usage alert portal."],
                impact=["+18% Enterprise ARPU in Q2", "Zero involuntary enterprise churn"],
            ),
        ),
        SlideCard(
            slide_id="s13",
            goal="Timeline roadmap with placeholder",
            action_title="Phased Q1-Q3 rollout sequences billing integration before legacy sunset",
            has_placeholders=True,
            layout_type=LayoutType.TIMELINE_ROADMAP,
            conclusion_device="so_what_bar",
            so_what_text="Gate 1 check at end of Q1: pause legacy sunset if churn exceeds 3.0%.",
            visual_spec=TimelineRoadmapSpec(
                periods=["Q1", "Q2", "Q3", "Q4"],
                bars=[
                    TimelineBar(workstream="Metering API", label="Build & Pilot (?)", start_period=0, end_period=1, emphasis=True, milestone_period=1),
                    TimelineBar(workstream="Legacy Sunset", label="Contract Migration", start_period=2, end_period=3, milestone_period=3),
                ],
            ),
        ),
        SlideCard(
            slide_id="s14",
            goal="Initiative one-pager",
            action_title="Initiative 1a assigns clear billing ownership to unlock $9.5M in Q1",
            evidence_ids=["EV-001"],
            layout_type=LayoutType.INITIATIVE_ONE_PAGER,
            visual_spec=InitiativeOnePagerSpec(
                aim="Deploy automated API overage metering for top 15% enterprise accounts",
                headline_impact="$9.5M EBITDA",
                rows=[
                    InitiativeActionRow(workstream="Billing Hook", key_actions="Instrument Stripe usage webhooks", impact="$6.0M", owner="VP Eng", timing="Q1 W4"),
                    InitiativeActionRow(workstream="Portal Alerts", key_actions="Launch 80% threshold emails", impact="$3.5M", owner="PM Lead", timing="Q1 W8"),
                ],
            ),
        ),
    ]

    brief = RequirementBrief(
        topic="Archetype Showcase",
        theme=ThemeName.SLATE,
        audience_persona="Board",
        decision_ask="Review v0.2 archetypes",
        approved_by_user=True,
    )
    out_pptx, _ = render_deck(cards=cards, output_path=tmp_path / "showcase.pptx", brief=brief, theme="slate")

    ok, errs = validate_ooxml_package(out_pptx)
    assert ok is True, errs

    geom_issues = audit_pptx_geometry(out_pptx)
    assert not any(i.category in {"overlap", "clipping"} for i in geom_issues), geom_issues

    prs = Presentation(str(out_pptx))
    assert len(prs.slides) == 14
    badge = find_shape_by_ca_id(prs.slides[12], "s13.placeholder.badge")
    assert badge is not None
    assert "ILLUSTRATIVE" in badge.text_frame.text

    pngs, contact_sheet, backend = render_previews(out_pptx, tmp_path / "previews")
    assert len(pngs) == 14
    assert contact_sheet is not None and Path(contact_sheet).exists()
    assert backend in {"powerpoint_com", "libreoffice_pypdfium2"}
