"""Quality assurance, linting, atomic JSON patch, and delivery manifest schemas."""

from __future__ import annotations

from enum import StrEnum
from typing import Any, Literal

from pydantic import BaseModel, Field


class LintSeverity(StrEnum):
    """Severity levels for deterministic consulting and visual audits."""

    ERROR = "error"
    WARNING = "warning"
    INFO = "info"


class LintIssue(BaseModel):
    """Single deterministic rule violation produced by ConsultingLinter."""

    code: str
    severity: LintSeverity
    slide_id: str = ""
    message: str
    suggestion: str = ""


class LintReport(BaseModel):
    """Aggregated ConsultingLinter output."""

    passed: bool
    issues: list[LintIssue] = Field(default_factory=list)
    ghost_deck_narrative: list[str] = Field(default_factory=list)
    estimated_total_minutes: float = 0.0
    total_speaker_words: int = 0


PatchOp = Literal[
    "set_text",
    "set_font_size",
    "move_resize",
    "set_color",
    "update_table_cell",
    "update_chart_series",
    "update_notes",
    "delete_element",
    "rerender_slide",
]


class SlidePatch(BaseModel):
    """Atomic element-level patch instruction keyed by slide_id and ca_id."""

    slide_id: str = Field(min_length=1)
    ca_id: str = Field(
        default="",
        description="Target element semantic ID (e.g. s03.title). Optional for update_notes or rerender_slide.",
    )
    op: PatchOp
    value: Any = None


class AuditIssue(BaseModel):
    """Geometric, overflow, or OOXML defect detected during QA."""

    slide_id: str
    ca_id: str = ""
    severity: LintSeverity
    category: str
    description: str
    suggested_patch: SlidePatch | None = None


class AuditReport(BaseModel):
    """Combined OOXML integrity, geometry audit, and preview rendering output."""

    pptx_path: str
    ooxml_valid: bool
    ooxml_errors: list[str] = Field(default_factory=list)
    issues: list[AuditIssue] = Field(default_factory=list)
    slide_png_paths: list[str] = Field(default_factory=list)
    contact_sheet_path: str | None = None
    preview_backend: str = "none"


class DeliveryManifest(BaseModel):
    """Final consulting delivery package manifest."""

    project_id: str
    deliverables_dir: str
    pptx_path: str
    sources_xlsx_path: str | None = None
    speaker_script_path: str
    executive_qa_path: str
    traceability_matrix_path: str
