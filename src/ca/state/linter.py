"""Deterministic English consulting methodology linter and Ghost Deck validator."""

from __future__ import annotations

import re

from ca.schemas.data_model import DataModelBundle, DecisionAudit, SourceTier
from ca.schemas.project import EngagementMode, RequirementBrief
from ca.schemas.qa import LintIssue, LintReport, LintSeverity
from ca.schemas.slide_card import (
    BarTableSpec,
    CalculationBridgeSpec,
    CaseExampleSpec,
    DonutGridSpec,
    DumbbellSpec,
    EstimateModelSpec,
    FrameworkDiagramSpec,
    FromToSpec,
    HarveyTableSpec,
    HeatmapSpec,
    InitiativeOnePagerSpec,
    IssueTreeSpec,
    KPIGridSpec,
    LayoutType,
    MarimekkoSpec,
    NativeChartSpec,
    NativeTableSpec,
    NumberedLeversSpec,
    ProcessFlowSpec,
    SlideCard,
    TextCardsSpec,
    TimelineRoadmapSpec,
    TwoColumnSpec,
)
from ca.schemas.storyline import StorylineOutline

BANNED_NOUN_TITLES: frozenset[str] = frozenset(
    {
        "overview",
        "background",
        "agenda",
        "summary",
        "market analysis",
        "current state",
        "key findings",
        "next steps",
        "conclusion",
        "introduction",
        "company overview",
        "financials",
        "executive summary",
        "appendix",
        "roadmap",
        "recommendations",
    }
)

STRUCTURAL_LAYOUTS: frozenset[LayoutType] = frozenset(
    {
        LayoutType.COVER,
        LayoutType.AGENDA_TRACKER,
        LayoutType.SECTION_DIVIDER,
    }
)

NUMBER_PATTERN = re.compile(
    r"(?:\$\s?\d+(?:[.,]\d+)?[BMKbmk]?|\b\d+(?:\.\d+)?%|\b\d+(?:\.\d+)?[xX]\b|\b\d{1,3}(?:,\d{3})+\b)"
)

ASSERTION_VERBS: frozenset[str] = frozenset(
    {
        "is",
        "are",
        "was",
        "were",
        "will",
        "can",
        "must",
        "should",
        "drives",
        "drive",
        "drove",
        "reduces",
        "reduce",
        "reduced",
        "increases",
        "increase",
        "increased",
        "grows",
        "grow",
        "grew",
        "captures",
        "capture",
        "delivers",
        "deliver",
        "unlocks",
        "unlock",
        "creates",
        "create",
        "outperforms",
        "outperform",
        "lags",
        "lag",
        "requires",
        "require",
        "remains",
        "remain",
        "accelerates",
        "accelerate",
        "cuts",
        "cut",
        "improves",
        "improve",
        "saves",
        "save",
        "generates",
        "generate",
        "exceeds",
        "exceed",
        "shows",
        "show",
        "enables",
        "enable",
        "shifts",
        "shift",
        "faces",
        "face",
        "beats",
        "beat",
        "achieves",
        "achieve",
    }
)


def _normalize_title(title: str) -> str:
    return re.sub(r"[^a-z0-9\s]", "", title.lower()).strip()


def _count_words(text: str) -> int:
    return len(re.findall(r"\b\w+(?:[-']\w+)*\b", text))


def _check_action_title(
    slide_id: str,
    title: str,
    is_structural: bool,
) -> list[LintIssue]:
    issues: list[LintIssue] = []
    if is_structural:
        return issues

    norm = _normalize_title(title)
    words = title.strip().split()
    if norm in BANNED_NOUN_TITLES:
        issues.append(
            LintIssue(
                code="GENERIC_TITLE",
                severity=LintSeverity.ERROR,
                slide_id=slide_id,
                message=f"Generic noun label '{title}' is prohibited as an Action Title.",
                suggestion="Rewrite as a full assertion sentence: Verb + Core Insight + Quantified Basis.",
            )
        )
        return issues

    if len(words) < 4:
        issues.append(
            LintIssue(
                code="TITLE_TOO_SHORT",
                severity=LintSeverity.ERROR,
                slide_id=slide_id,
                message=f"Action Title '{title}' has only {len(words)} words and lacks a complete assertion.",
                suggestion="Expand to an 8-18 word insight sentence stating the key takeaway.",
            )
        )
    elif len(words) > 22:
        issues.append(
            LintIssue(
                code="TITLE_TOO_LONG",
                severity=LintSeverity.WARNING,
                slide_id=slide_id,
                message=f"Action Title exceeds 22 words ({len(words)} words) and risks wrapping past 2 lines.",
                suggestion="Tighten to 8-18 words so it fits cleanly in 2 lines.",
            )
        )

    lower_tokens = {re.sub(r"[^a-z]", "", w.lower()) for w in words}
    if len(words) >= 4 and not (lower_tokens & ASSERTION_VERBS) and not any(
        w.lower().endswith(("s", "ed", "es")) for w in words[1:]
    ):
        issues.append(
            LintIssue(
                code="WEAK_ACTION_TITLE",
                severity=LintSeverity.WARNING,
                slide_id=slide_id,
                message=f"Action Title '{title}' may read as a topic label rather than an active claim.",
                suggestion="Include a clear active verb stating 'so what' or directional impact.",
            )
        )
    return issues


def _extract_card_text(card: SlideCard) -> str:
    parts: list[str] = [card.action_title, *card.key_message]
    spec = card.visual_spec
    if isinstance(spec, NativeChartSpec):
        parts.extend([spec.title, spec.takeaway_headline, *spec.takeaway_bullets])
        for s in spec.series:
            parts.extend(str(v) for v in s.values)
    elif isinstance(spec, NativeTableSpec):
        parts.extend(spec.headers)
        for row in spec.rows:
            parts.extend(row)
    elif isinstance(spec, KPIGridSpec):
        for m in spec.metrics:
            parts.extend([m.label, m.value, m.delta, m.context])
        parts.extend(spec.synthesis_bullets)
    elif isinstance(spec, FrameworkDiagramSpec):
        for n in spec.nodes:
            parts.extend([n.title, n.body, n.tag])
    elif isinstance(spec, TwoColumnSpec):
        parts.extend([spec.left_title, *spec.left_bullets, spec.right_title, *spec.right_bullets, spec.bottom_takeaway])
    elif isinstance(spec, ProcessFlowSpec):
        for st in spec.steps:
            parts.extend([st.title, st.body, st.tag])
        parts.append(spec.bottom_callout)
    elif isinstance(spec, TextCardsSpec):
        parts.extend([spec.subtitle, spec.quote_text])
        for c in spec.cards:
            parts.extend([c.heading, *c.bullets, c.owner, c.timeline])
    elif isinstance(spec, HarveyTableSpec):
        parts.extend(spec.criteria_headers)
        for r in spec.rows:
            parts.extend([r.label, r.metric_value, r.verdict])
    elif isinstance(spec, HeatmapSpec):
        parts.extend(spec.headers)
        for r in spec.rows:
            parts.extend([r.label, r.verdict_note, *(str(v) for v in r.values)])
    elif isinstance(spec, BarTableSpec):
        parts.extend([spec.label_header, *spec.measure_headers])
        for r in spec.rows:
            parts.extend([r.label, r.note, *(str(v) for v in r.values)])
    elif isinstance(spec, DumbbellSpec):
        for r in spec.rows:
            parts.extend([r.label, str(r.from_val), str(r.to_val), r.change_display])
    elif isinstance(spec, MarimekkoSpec):
        parts.extend([spec.width_label, *spec.row_labels, *spec.takeaway_bullets])
        for c in spec.columns:
            parts.append(c.label)
    elif isinstance(spec, DonutGridSpec):
        for it in spec.items:
            parts.extend([it.label, it.subtitle, f"{it.share_pct}%", *it.drivers])
    elif isinstance(spec, FromToSpec):
        parts.extend([spec.from_label, spec.to_label])
        for r in spec.rows:
            parts.extend([r.dimension, r.from_state, r.to_state, r.impact_note])
    elif isinstance(spec, IssueTreeSpec):
        def _walk_tree(node) -> None:
            parts.extend([node.label, node.value])
            for ch in node.children:
                _walk_tree(ch)
        _walk_tree(spec.root)
    elif isinstance(spec, CalculationBridgeSpec):
        for t in spec.terms:
            parts.extend([t.label, t.value])
        parts.extend(spec.assumptions)
    elif isinstance(spec, EstimateModelSpec):
        parts.append(spec.result_label)
        for d in spec.drivers:
            parts.extend([d.label, d.base_display, d.basis])
    elif isinstance(spec, NumberedLeversSpec):
        for it in spec.items:
            parts.extend([it.code, it.title, it.description, it.impact])
    elif isinstance(spec, CaseExampleSpec):
        parts.extend([spec.subject, *spec.situation, *spec.approach, *spec.impact])
    elif isinstance(spec, TimelineRoadmapSpec):
        parts.extend(spec.periods)
        for b in spec.bars:
            parts.extend([b.workstream, b.label])
    elif isinstance(spec, InitiativeOnePagerSpec):
        parts.extend([spec.aim, spec.headline_impact])
        for r in spec.rows:
            parts.extend([r.workstream, r.key_actions, r.impact, r.owner, r.timing])
    if card.so_what_text:
        parts.append(card.so_what_text)
    if card.basis_strip:
        parts.append(card.basis_strip)
    return " ".join(p for p in parts if p)


def _extract_body_words(card: SlideCard) -> int:
    text = _extract_card_text(card)
    return max(0, _count_words(text) - _count_words(card.action_title))


class ConsultingLinter:
    """Deterministic validator enforcing English consulting discipline."""

    def lint_storyline(self, storyline: StorylineOutline) -> LintReport:
        """Validate Action Titles, MECE branch linkage, and build Ghost Deck narrative."""
        issues: list[LintIssue] = []
        for stub in storyline.slides:
            is_struct = stub.is_structural_slide or stub.layout_hint in {
                LayoutType.COVER.value,
                LayoutType.AGENDA_TRACKER.value,
                LayoutType.SECTION_DIVIDER.value,
            }
            issues.extend(_check_action_title(stub.slide_id, stub.action_title, is_struct))

        if storyline.mece_branches:
            stub_ids = {s.slide_id for s in storyline.slides}
            for branch in storyline.mece_branches:
                if not branch.slide_ids:
                    issues.append(
                        LintIssue(
                            code="EMPTY_MECE_BRANCH",
                            severity=LintSeverity.WARNING,
                            message=f"MECE branch '{branch.branch_id}' has no linked slide_ids.",
                            suggestion="Map every MECE branch to one or more slides.",
                        )
                    )
                missing = [sid for sid in branch.slide_ids if sid not in stub_ids]
                if missing:
                    issues.append(
                        LintIssue(
                            code="UNKNOWN_BRANCH_SLIDE",
                            severity=LintSeverity.ERROR,
                            message=f"MECE branch '{branch.branch_id}' references unknown slides: {missing}.",
                        )
                    )

        has_errors = any(i.severity == LintSeverity.ERROR for i in issues)
        return LintReport(
            passed=not has_errors,
            issues=issues,
            ghost_deck_narrative=storyline.ghost_deck_narrative,
        )

    def lint_data_model(
        self,
        data_model: DataModelBundle,
        engagement_mode: EngagementMode = EngagementMode.DECK_DETAILED,
    ) -> LintReport:
        """Validate DataPoint provenance, formula dependency links, source tiers, and '?' placeholders."""
        issues: list[LintIssue] = []
        dp_ids = {dp.dp_id for dp in data_model.data_points}

        for dp in data_model.data_points:
            # Derived formula reference check
            refs = set(dp.derived_from)
            if dp.calc:
                refs.update(dp.calc.args)
            missing_refs = sorted(r for r in refs if r not in dp_ids)
            if missing_refs:
                issues.append(
                    LintIssue(
                        code="BROKEN_FORMULA_REF",
                        severity=LintSeverity.ERROR,
                        slide_id=dp.used_in,
                        message=f"DataPoint '{dp.dp_id}' references unknown inputs {missing_refs}.",
                        suggestion="Ensure every dp_id listed in derived_from / calc.args exists in data_points.",
                    )
                )

            if dp.placeholder or dp.value == "?":
                sev = (
                    LintSeverity.INFO
                    if engagement_mode == EngagementMode.DECK_FLOW
                    else LintSeverity.WARNING
                )
                issues.append(
                    LintIssue(
                        code="OPEN_PLACEHOLDER",
                        severity=sev,
                        slide_id=dp.used_in,
                        message=f"DataPoint '{dp.dp_id}' ({dp.label}) is an open '?' placeholder.",
                        suggestion="Resolve via Checkpoint 3 MCQ (sourced estimate, user upload, or wider search) or keep '?'.",
                    )
                )
                continue

            if not refs:
                if dp.source_tier == SourceTier.T4:
                    issues.append(
                        LintIssue(
                            code="T4_SOURCE_DISALLOWED",
                            severity=LintSeverity.WARNING,
                            slide_id=dp.used_in,
                            message=f"DataPoint '{dp.dp_id}' relies on T4 source '{dp.source_name or dp.url}'.",
                            suggestion="Replace with a T1/T2 primary filing, regulator, or audited client record.",
                        )
                    )
                if not dp.excerpt and not dp.evidence_id and not dp.is_estimate:
                    issues.append(
                        LintIssue(
                            code="MISSING_EXCERPT",
                            severity=LintSeverity.WARNING,
                            slide_id=dp.used_in,
                            message=f"DataPoint '{dp.dp_id}' lacks both an EV-xxx link and a verbatim source excerpt.",
                            suggestion="Attach evidence_id or quote the verbatim excerpt + locator.",
                        )
                    )

        for req in data_model.data_requirements:
            if req.status != "resolved":
                sev = (
                    LintSeverity.INFO
                    if engagement_mode == EngagementMode.DECK_FLOW
                    else LintSeverity.WARNING
                )
                issues.append(
                    LintIssue(
                        code="OPEN_DATA_REQUIREMENT",
                        severity=sev,
                        slide_id=req.slide_id,
                        message=f"Missing data requirement '{req.req_id}': {req.description}.",
                        suggestion="Present multiple-choice resolution options at Checkpoint 3.",
                    )
                )

        has_errors = any(i.severity == LintSeverity.ERROR for i in issues)
        return LintReport(passed=not has_errors, issues=issues)

    def lint_slide_cards(
        self,
        cards: list[SlideCard],
        brief: RequirementBrief | None = None,
        data_model: DataModelBundle | None = None,
        decision_audit: DecisionAudit | None = None,
    ) -> LintReport:
        """Validate Action Titles, numeric provenance, density, conclusion variety, and 130-150 WPM pacing."""
        issues: list[LintIssue] = []
        ghost_deck: list[str] = []

        consecutive_layout = 0
        prev_layout: LayoutType | None = None
        total_sec = 0
        total_speaker_words = 0

        closing_devices_counted = 0
        consecutive_closing = 0
        prev_closing = ""
        content_slide_count = 0

        dp_by_id = {dp.dp_id: dp for dp in data_model.data_points} if data_model else {}

        for idx, card in enumerate(cards, start=1):
            is_struct = card.layout_type in STRUCTURAL_LAYOUTS
            ghost_deck.append(f"{idx}. [{card.slide_id}] {card.action_title}")
            issues.extend(_check_action_title(card.slide_id, card.action_title, is_struct))

            if not is_struct:
                content_slide_count += 1

            # Numerical grounding rule (accepts EV-xxx, DataPoint IDs, or modeled_assumptions)
            has_grounding = bool(card.evidence_ids or card.data_point_ids or card.modeled_assumptions)
            if not is_struct and not has_grounding:
                card_text = _extract_card_text(card)
                numbers = NUMBER_PATTERN.findall(card_text)
                if numbers:
                    issues.append(
                        LintIssue(
                            code="UNVERIFIED_NUMBER",
                            severity=LintSeverity.ERROR,
                            slide_id=card.slide_id,
                            message=f"Found ungrounded metrics {numbers[:4]} with no evidence_ids, data_point_ids, or modeled_assumptions.",
                            suggestion="Attach EV-xxx or dp_id provenance, or replace unverified values with '?' placeholder.",
                        )
                    )

            # Check if card points to any placeholder DataPoint
            if any(
                (dp_by_id.get(did) and (dp_by_id[did].placeholder or dp_by_id[did].value == "?"))
                for did in card.data_point_ids
            ) and not card.has_placeholders:
                issues.append(
                    LintIssue(
                        code="PLACEHOLDER_FLAG_RECOMMENDED",
                        severity=LintSeverity.INFO,
                        slide_id=card.slide_id,
                        message=f"Slide '{card.slide_id}' uses placeholder DataPoints; renderer will display ILLUSTRATIVE — DATA NEEDED badge.",
                    )
                )

            # Slide body word density check
            body_words = _extract_body_words(card)
            if not is_struct and body_words > 145:
                issues.append(
                    LintIssue(
                        code="SLIDE_OVERCROWDED",
                        severity=LintSeverity.WARNING,
                        slide_id=card.slide_id,
                        message=f"Body text contains {body_words} words (target <= 110-130 words for scannability).",
                        suggestion="Move background explanation into speaker_track.verbal_elaboration.",
                    )
                )

            # Layout fatigue & conclusion device variety checks
            if not is_struct:
                if card.layout_type == prev_layout:
                    consecutive_layout += 1
                else:
                    consecutive_layout = 1
                    prev_layout = card.layout_type
                if consecutive_layout > 2:
                    issues.append(
                        LintIssue(
                            code="LAYOUT_FATIGUE",
                            severity=LintSeverity.WARNING,
                            slide_id=card.slide_id,
                            message=f"Layout '{card.layout_type.value}' repeats {consecutive_layout} consecutive times.",
                            suggestion="Alternate visual primitives (e.g. chart, table, matrix, KPI band, dumbbell) to maintain rhythm.",
                        )
                    )

                if card.conclusion_device in {"callout", "so_what_bar", "so_what_line"}:
                    closing_devices_counted += 1
                    if card.conclusion_device == prev_closing:
                        consecutive_closing += 1
                    else:
                        consecutive_closing = 1
                        prev_closing = card.conclusion_device
                    if consecutive_closing >= 3:
                        issues.append(
                            LintIssue(
                                code="CONCLUSION_MONOTONY",
                                severity=LintSeverity.WARNING,
                                slide_id=card.slide_id,
                                message=f"Closing device '{card.conclusion_device}' repeats 3+ consecutive slides.",
                                suggestion="Vary slide closures across none, takeaway_sidebar, callout, so_what_bar, and so_what_line.",
                            )
                        )
                else:
                    consecutive_closing = 0
                    prev_closing = ""

            # Co-source SpeakerTrack pacing check (130-150 WPM)
            track = card.speaker_track
            spoken_text = " ".join(
                p
                for p in (
                    track.opening_hook,
                    track.transition_from_prev,
                    track.placement_rationales,
                    track.verbal_elaboration,
                )
                if p
            )
            words = _count_words(spoken_text)
            total_speaker_words += words
            total_sec += track.timing_sec
            if words > 0:
                wpm = (words / track.timing_sec) * 60.0
                if wpm > 175.0:
                    issues.append(
                        LintIssue(
                            code="SPEAKER_PACING_FAST",
                            severity=LintSeverity.WARNING,
                            slide_id=card.slide_id,
                            message=f"Speaker notes imply {wpm:.0f} WPM ({words} words in {track.timing_sec}s), above the 130-150 WPM executive range.",
                            suggestion="Increase timing_sec or trim spoken elaboration.",
                        )
                    )

        if content_slide_count >= 5 and (closing_devices_counted / content_slide_count) > 0.40:
            issues.append(
                LintIssue(
                    code="CONCLUSION_MONOTONY",
                    severity=LintSeverity.WARNING,
                    message=(
                        f"Callout / so_what closing devices appear on {closing_devices_counted}/{content_slide_count} "
                        "content slides (>40%). Vary slide closures so the Action Title carries most slides."
                    ),
                )
            )

        if (
            brief is not None
            and brief.engagement_mode == EngagementMode.DECK_DETAILED
            and content_slide_count >= 4
            and decision_audit is None
        ):
            issues.append(
                LintIssue(
                    code="MISSING_DECISION_AUDIT",
                    severity=LintSeverity.WARNING,
                    message="Full detailed deck lacks a Step 2b pre-slide DecisionAudit (02b_decision_audit.json).",
                    suggestion="Run exec-qa-critic in Step 2b mode and save via ca_save_decision_audit.",
                )
            )

        est_minutes = round(total_sec / 60.0, 2)
        if brief is not None and total_sec > 0:
            target_sec = brief.duration_minutes * 60.0
            drift = abs(total_sec - target_sec) / target_sec
            if drift > 0.25:
                issues.append(
                    LintIssue(
                        code="DURATION_MISMATCH",
                        severity=LintSeverity.WARNING,
                        message=f"Total speaker timing ({est_minutes:.1f} min) differs by >25% from target {brief.duration_minutes} min.",
                        suggestion="Adjust per-slide timing_sec or slide count to align with meeting duration.",
                    )
                )

        has_errors = any(i.severity == LintSeverity.ERROR for i in issues)
        return LintReport(
            passed=not has_errors,
            issues=issues,
            ghost_deck_narrative=ghost_deck,
            estimated_total_minutes=est_minutes,
            total_speaker_words=total_speaker_words,
        )
