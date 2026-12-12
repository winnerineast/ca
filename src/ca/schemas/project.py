"""Project state, intake triage, and Hard Stop 1 requirement brief schemas."""

from __future__ import annotations

from datetime import datetime, timezone
from enum import StrEnum

from pydantic import BaseModel, Field


def utc_now() -> datetime:
    """Return current UTC timestamp."""
    return datetime.now(timezone.utc)


class ProjectPhase(StrEnum):
    """Lifecycle phases for a Consultant Agent project."""

    INTAKE = "intake"
    BRIEF_LOCKED = "brief_locked"
    STORYLINE_LOCKED = "storyline_locked"
    CARDS_READY = "cards_ready"
    RENDERED = "rendered"
    QA_PASSED = "qa_passed"
    DELIVERED = "delivered"


class ScenarioMode(StrEnum):
    """Supported presentation narrative playbooks."""

    CONSULTING = "consulting"
    PITCH = "pitch"
    COURSE = "course"
    ACADEMIC = "academic"


class EngagementMode(StrEnum):
    """Supported workflow engagement depths inspired by McKinsey practice."""

    DECK_DETAILED = "deck_detailed"
    DECK_FLOW = "deck_flow"
    COMPILE = "compile"
    SINGLE_SLIDE = "single_slide"


class ThemeName(StrEnum):
    """Seven firm-neutral executive color and typography themes."""

    NAVY = "navy"
    CRIMSON = "crimson"
    FOREST = "forest"
    MONO = "mono"
    VIVID = "vivid"
    SLATE = "slate"
    TERRACOTTA = "terracotta"


class AudienceGranularity(StrEnum):
    """Target audience decision-making level."""

    BOARD = "board"
    CFO = "cfo"
    CTO = "cto"
    OPERATOR = "operator"
    ACADEMIC = "academic"


class GateApproval(BaseModel):
    """Human-in-the-loop gate approval record."""

    approved: bool = False
    approved_at: datetime | None = None
    notes: str = ""
    fast_lane_bypass: bool = False


class ProjectState(BaseModel):
    """Top-level persisted project state stored in .ca/<project_id>/state.json."""

    project_id: str
    workspace_dir: str
    topic: str = ""
    phase: ProjectPhase = ProjectPhase.INTAKE
    engagement_mode: str = EngagementMode.DECK_DETAILED.value
    theme: str = ThemeName.NAVY.value
    decision_audit_completed: bool = False
    gates: dict[str, GateApproval] = Field(
        default_factory=lambda: {
            "brief": GateApproval(),
            "storyline": GateApproval(),
        }
    )
    template_path: str | None = None
    evidence_count: int = 0
    latest_pptx_path: str | None = None
    latest_xlsx_path: str | None = None
    fast_lane_mode: bool = False
    created_at: datetime = Field(default_factory=utc_now)
    updated_at: datetime = Field(default_factory=utc_now)


class IntakeSummary(BaseModel):
    """Triage summary recorded during silent pre-research (01_intake.json)."""

    project_id: str
    input_mode: str = Field(
        default="sparse_prompt",
        description="One of sparse_prompt, mixed_bundle, or existing_deck_refactor.",
    )
    ingested_files: list[str] = Field(default_factory=list)
    evidence_count: int = 0
    missing_context: list[str] = Field(default_factory=list)
    recommended_questions: list[str] = Field(default_factory=list)
    created_at: datetime = Field(default_factory=utc_now)


class RequirementBrief(BaseModel):
    """Locked Hard Stop 1 requirement specification (02_brief.json)."""

    topic: str = Field(min_length=1)
    scenario_mode: ScenarioMode = ScenarioMode.CONSULTING
    engagement_mode: EngagementMode = EngagementMode.DECK_DETAILED
    theme: ThemeName = ThemeName.NAVY
    audience_persona: str = Field(min_length=1)
    audience_granularity: AudienceGranularity = AudienceGranularity.BOARD
    decision_ask: str = Field(min_length=1)
    duration_minutes: int = Field(default=15, ge=1, le=240)
    slide_count_range: tuple[int, int] = (6, 15)
    tone: str = "executive_analytical"
    brand_template_path: str | None = None
    constraints: list[str] = Field(default_factory=list)
    approved_by_user: bool = False
    approved_at: datetime | None = None
