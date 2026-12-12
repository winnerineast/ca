"""On-disk .ca/<project_id>/ project store with hard-stop gate enforcement."""

from __future__ import annotations

import json
import re
from pathlib import Path

from ca.schemas.data_model import DataModelBundle, DecisionAudit
from ca.schemas.project import (
    GateApproval,
    IntakeSummary,
    ProjectPhase,
    ProjectState,
    RequirementBrief,
    utc_now,
)
from ca.schemas.slide_card import SlideCard
from ca.schemas.storyline import StorylineOutline


class GateLockedError(RuntimeError):
    """Raised when an operation attempts to bypass an unapproved Hard Stop gate."""


def _sanitize_project_id(raw: str) -> str:
    slug = re.sub(r"[^a-zA-Z0-9_-]+", "-", raw.strip().lower()).strip("-")
    return slug or "default-deck"


class ProjectStore:
    """Manages persistent JSON state under <workspace>/.ca/<project_id>/."""

    def __init__(self, workspace_dir: str | Path, project_id: str) -> None:
        self.workspace_dir = Path(workspace_dir).resolve()
        self.project_id = _sanitize_project_id(project_id)
        self.root = self.workspace_dir / ".ca" / self.project_id
        self.evidence_dir = self.root / "evidence"
        self.assets_dir = self.evidence_dir / "assets"
        self.previews_dir = self.root / "previews"
        self.backups_dir = self.root / "backups"
        self.deliverables_dir = self.root / "deliverables"

    @property
    def state_path(self) -> Path:
        return self.root / "state.json"

    @property
    def intake_path(self) -> Path:
        return self.root / "01_intake.json"

    @property
    def brief_path(self) -> Path:
        return self.root / "02_brief.json"

    @property
    def decision_audit_path(self) -> Path:
        return self.root / "02b_decision_audit.json"

    @property
    def storyline_path(self) -> Path:
        return self.root / "03_storyline.json"

    @property
    def data_model_path(self) -> Path:
        return self.root / "03b_data_model.json"

    @property
    def slide_cards_path(self) -> Path:
        return self.root / "04_slide_cards.json"

    @property
    def template_profile_path(self) -> Path:
        return self.root / "template_profile.json"

    def ensure_dirs(self) -> None:
        """Create project workspace subdirectories if missing."""
        for path in (
            self.root,
            self.evidence_dir,
            self.assets_dir,
            self.previews_dir,
            self.backups_dir,
            self.deliverables_dir,
        ):
            path.mkdir(parents=True, exist_ok=True)

    def init_project(self, topic: str = "", fast_lane_mode: bool = False) -> ProjectState:
        """Initialize or resume a project in .ca/<project_id>/."""
        self.ensure_dirs()
        if self.state_path.exists():
            state = self.load_state()
            if topic and not state.topic:
                state.topic = topic
            if fast_lane_mode:
                state.fast_lane_mode = True
            self.save_state(state)
            return state

        state = ProjectState(
            project_id=self.project_id,
            workspace_dir=str(self.workspace_dir),
            topic=topic,
            fast_lane_mode=fast_lane_mode,
        )
        self.save_state(state)
        return state

    def load_state(self) -> ProjectState:
        """Load ProjectState from state.json."""
        if not self.state_path.exists():
            raise FileNotFoundError(f"Project '{self.project_id}' is not initialized at {self.root}")
        return ProjectState.model_validate_json(self.state_path.read_text(encoding="utf-8"))

    def save_state(self, state: ProjectState) -> None:
        """Persist ProjectState atomically."""
        self.ensure_dirs()
        state.updated_at = utc_now()
        self.state_path.write_text(state.model_dump_json(indent=2), encoding="utf-8")

    def save_intake(self, intake: IntakeSummary) -> None:
        """Persist 01_intake.json."""
        self.ensure_dirs()
        self.intake_path.write_text(intake.model_dump_json(indent=2), encoding="utf-8")

    def load_intake(self) -> IntakeSummary | None:
        if not self.intake_path.exists():
            return None
        return IntakeSummary.model_validate_json(self.intake_path.read_text(encoding="utf-8"))

    def save_brief(self, brief: RequirementBrief, fast_lane: bool = False) -> ProjectState:
        """Save Hard Stop 1 requirement brief and lock gate when approved."""
        state = self.load_state()
        if brief.approved_by_user and brief.approved_at is None:
            brief.approved_at = utc_now()
        self.brief_path.write_text(brief.model_dump_json(indent=2), encoding="utf-8")

        if brief.brand_template_path:
            state.template_path = brief.brand_template_path
        if brief.topic:
            state.topic = brief.topic
        state.engagement_mode = brief.engagement_mode.value
        state.theme = brief.theme.value
        if fast_lane:
            state.fast_lane_mode = True

        state.gates["brief"] = GateApproval(
            approved=brief.approved_by_user,
            approved_at=brief.approved_at if brief.approved_by_user else None,
            fast_lane_bypass=fast_lane and not brief.approved_by_user,
        )
        if brief.approved_by_user and state.phase == ProjectPhase.INTAKE:
            state.phase = ProjectPhase.BRIEF_LOCKED
        self.save_state(state)
        return state

    def load_brief(self) -> RequirementBrief | None:
        if not self.brief_path.exists():
            return None
        return RequirementBrief.model_validate_json(self.brief_path.read_text(encoding="utf-8"))

    def save_decision_audit(self, audit: DecisionAudit) -> ProjectState:
        """Persist Step 2b pre-slide DecisionAudit (02b_decision_audit.json)."""
        state = self.load_state()
        self.decision_audit_path.write_text(audit.model_dump_json(indent=2), encoding="utf-8")
        state.decision_audit_completed = True
        self.save_state(state)
        return state

    def load_decision_audit(self) -> DecisionAudit | None:
        if not self.decision_audit_path.exists():
            return None
        return DecisionAudit.model_validate_json(self.decision_audit_path.read_text(encoding="utf-8"))

    def save_data_model(self, bundle: DataModelBundle) -> ProjectState:
        """Persist zero-fabrication DataPoint & DataRequirement ledger (03b_data_model.json)."""
        state = self.load_state()
        self.data_model_path.write_text(bundle.model_dump_json(indent=2), encoding="utf-8")
        self.save_state(state)
        return state

    def load_data_model(self) -> DataModelBundle | None:
        if not self.data_model_path.exists():
            return None
        return DataModelBundle.model_validate_json(self.data_model_path.read_text(encoding="utf-8"))

    def save_storyline(self, storyline: StorylineOutline, fast_lane: bool = False) -> ProjectState:
        """Save Hard Stop 2 storyline; requires brief gate unless fast_lane=True."""
        state = self.load_state()
        use_fast_lane = fast_lane or state.fast_lane_mode
        brief_gate = state.gates.get("brief", GateApproval())
        if not brief_gate.approved and not use_fast_lane:
            raise GateLockedError(
                "Hard Stop 1 ('brief') must be approved by the user before locking a storyline."
            )

        if storyline.approved_by_user and storyline.approved_at is None:
            storyline.approved_at = utc_now()
        self.storyline_path.write_text(storyline.model_dump_json(indent=2), encoding="utf-8")

        state.gates["storyline"] = GateApproval(
            approved=storyline.approved_by_user,
            approved_at=storyline.approved_at if storyline.approved_by_user else None,
            fast_lane_bypass=use_fast_lane and not storyline.approved_by_user,
        )
        if storyline.approved_by_user:
            state.phase = ProjectPhase.STORYLINE_LOCKED
        self.save_state(state)
        return state

    def load_storyline(self) -> StorylineOutline | None:
        if not self.storyline_path.exists():
            return None
        return StorylineOutline.model_validate_json(self.storyline_path.read_text(encoding="utf-8"))

    def save_slide_cards(self, cards: list[SlideCard], fast_lane: bool = False) -> ProjectState:
        """Save 04_slide_cards.json; requires storyline gate unless fast_lane=True."""
        state = self.load_state()
        use_fast_lane = fast_lane or state.fast_lane_mode
        story_gate = state.gates.get("storyline", GateApproval())
        if not story_gate.approved and not use_fast_lane:
            raise GateLockedError(
                "Hard Stop 2 ('storyline') must be approved by the user before saving Slide Cards."
            )

        payload = [card.model_dump(mode="json") for card in cards]
        self.slide_cards_path.write_text(json.dumps(payload, indent=2), encoding="utf-8")
        if use_fast_lane:
            state.fast_lane_mode = True
        state.phase = ProjectPhase.CARDS_READY
        self.save_state(state)
        return state

    def load_slide_cards(self) -> list[SlideCard]:
        if not self.slide_cards_path.exists():
            return []
        raw = json.loads(self.slide_cards_path.read_text(encoding="utf-8"))
        return [SlideCard.model_validate(item) for item in raw]

    def require_gates_for_render(self, fast_lane: bool = False) -> ProjectState:
        """Enforce Hard Stop 1 & Hard Stop 2 gates prior to OOXML deck rendering."""
        state = self.load_state()
        use_fast_lane = fast_lane or state.fast_lane_mode
        if use_fast_lane:
            return state

        brief_ok = state.gates.get("brief", GateApproval()).approved
        story_ok = state.gates.get("storyline", GateApproval()).approved
        missing: list[str] = []
        if not brief_ok:
            missing.append("Hard Stop 1 (brief)")
        if not story_ok:
            missing.append("Hard Stop 2 (storyline)")
        if missing:
            raise GateLockedError(
                f"Cannot render deck before user approval of: {', '.join(missing)}."
            )
        return state

    def mark_rendered(self, pptx_path: str | Path) -> ProjectState:
        state = self.load_state()
        state.latest_pptx_path = str(Path(pptx_path).resolve())
        state.phase = ProjectPhase.RENDERED
        self.save_state(state)
        return state

    def mark_qa_passed(self) -> ProjectState:
        state = self.load_state()
        state.phase = ProjectPhase.QA_PASSED
        self.save_state(state)
        return state

    def mark_delivered(self) -> ProjectState:
        state = self.load_state()
        state.phase = ProjectPhase.DELIVERED
        self.save_state(state)
        return state

    def save_template_profile(self, profile_dict: dict) -> None:
        self.ensure_dirs()
        self.template_profile_path.write_text(json.dumps(profile_dict, indent=2), encoding="utf-8")

    def load_template_profile(self) -> dict | None:
        if not self.template_profile_path.exists():
            return None
        return json.loads(self.template_profile_path.read_text(encoding="utf-8"))
