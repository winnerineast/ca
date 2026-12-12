"""Hard Stop 2 storyline, SCQA, MECE hypothesis tree, and Ghost Deck schemas."""

from __future__ import annotations

from datetime import datetime

from pydantic import BaseModel, Field, model_validator


class SCQAStructure(BaseModel):
    """Minto Situation-Complication-Question-Answer narrative spine."""

    situation: str = Field(min_length=1)
    complication: str = Field(min_length=1)
    question: str = Field(min_length=1)
    answer: str = Field(min_length=1)


class MECEBranch(BaseModel):
    """Mutually exclusive, collectively exhaustive analytical branch."""

    branch_id: str = Field(min_length=1)
    title: str = Field(min_length=1)
    hypothesis: str = Field(min_length=1)
    economic_drivers: list[str] = Field(default_factory=list)
    required_evidence: list[str] = Field(default_factory=list)
    decision_impact: str = ""
    slide_ids: list[str] = Field(default_factory=list)


class SlideOutlineStub(BaseModel):
    """Lightweight slide stub approved at Hard Stop 2 before full SlideCard expansion."""

    slide_id: str = Field(min_length=1)
    section: str = Field(min_length=1)
    action_title: str = Field(min_length=1)
    evidence_ids: list[str] = Field(default_factory=list)
    layout_hint: str = "executive_summary"
    is_structural_slide: bool = False


class StorylineOutline(BaseModel):
    """Locked Hard Stop 2 storyline artifact (03_storyline.json)."""

    governing_thought: str = Field(min_length=1)
    scqa: SCQAStructure | None = None
    mece_branches: list[MECEBranch] = Field(default_factory=list)
    slides: list[SlideOutlineStub] = Field(min_length=1)
    ghost_deck_narrative: list[str] = Field(default_factory=list)
    approved_by_user: bool = False
    approved_at: datetime | None = None

    @model_validator(mode="after")
    def build_ghost_deck(self) -> StorylineOutline:
        """Populate ghost_deck_narrative automatically from slide action titles."""
        self.ghost_deck_narrative = [
            f"{idx}. [{stub.slide_id}] {stub.action_title}"
            for idx, stub in enumerate(self.slides, start=1)
        ]
        return self
