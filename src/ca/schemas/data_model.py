"""Zero-fabrication DataPoint, live CalcSpec, DataRequirement, and Step 2b DecisionAudit schemas."""

from __future__ import annotations

from enum import StrEnum
from typing import Literal

from pydantic import BaseModel, Field


class SourceTier(StrEnum):
    """Source credibility hierarchy (prefer T1/T2; reject T4)."""

    T1 = "T1"  # Official filings, regulators, central statistics, peer-reviewed papers
    T2 = "T2"  # Reputable industry research, audited corporate documents, primary interviews
    T3 = "T3"  # Secondary articles citing primary sources (trace to primary when possible)
    T4 = "T4"  # Unverified blogs, vendor marketing claims, generic aggregators


class SourceGrade(StrEnum):
    """Audit verification grade written into <deck>-sources.xlsx."""

    A = "A"  # T1/T2 verified with verbatim excerpt & locator
    B = "B"  # Secondary or modeled estimate with explicit assumptions
    C = "C"  # Needs verification / weak source tier
    E = "E"  # Derived / calculated from sourced inputs via live Excel formula


class CalcSpec(BaseModel):
    """Machine-readable formula specification compiled into live Excel formulas."""

    op: Literal["sum", "diff", "mul", "div", "ratio", "pct_change", "cagr", "custom_excel"]
    args: list[str] = Field(
        default_factory=list,
        description="Ordered list of DataPoint dp_id references used as inputs.",
    )
    periods: int | None = Field(default=None, ge=1)
    excel_expr: str = Field(
        default="",
        description="Optional custom Excel expression using dp_id tokens replaced with cell coordinates.",
    )


class SensitivityRange(BaseModel):
    """Low/high sensitivity bounds for estimate drivers."""

    low: float
    high: float
    basis: str = ""


class DataPoint(BaseModel):
    """Single traced figure, quote, or explicit '?' placeholder."""

    dp_id: str = Field(min_length=1)
    label: str = Field(min_length=1)
    value: float | str | None = None
    placeholder: bool = False
    placeholder_label: str = ""
    unit: str = ""
    period: str = ""
    evidence_id: str = ""
    source_name: str = ""
    source_type: str = ""
    source_tier: SourceTier = SourceTier.T2
    url: str = ""
    excerpt: str = ""
    locator: str = ""
    accessed: str = ""
    used_in: str = ""
    derived_from: list[str] = Field(default_factory=list)
    formula: str = ""
    calc: CalcSpec | None = None
    is_estimate: bool = False
    assumptions: list[str] = Field(default_factory=list)
    sensitivity: SensitivityRange | None = None


class DataRequirement(BaseModel):
    """Explicit gap record when a required metric cannot be sourced."""

    req_id: str = Field(min_length=1)
    slide_id: str = Field(min_length=1)
    description: str = Field(min_length=1)
    unit: str = ""
    period: str = ""
    status: Literal["needed", "not_found", "resolved"] = "needed"
    candidate_sources: list[str] = Field(default_factory=list)
    recommended_options: list[str] = Field(default_factory=list)


class DecisionGate(BaseModel):
    """Quantitative operational trigger derived from the DecisionAudit failure threshold."""

    metric: str
    threshold: str
    check_timing: str
    action_if_crossed: str


class DecisionAudit(BaseModel):
    """Step 2b pre-slide adversarial audit testing recommendation robustness."""

    constraints_and_known_costs: list[str] = Field(default_factory=list)
    strongest_alternative: str = Field(min_length=1)
    alternative_comparison: str = ""
    failure_threshold: str = Field(min_length=1)
    base_case_headline: str = ""
    stress_case_headline: str = ""
    holds_in_stress_case: bool = True
    gap_closing_options: list[str] = Field(default_factory=list)
    decision_gates: list[DecisionGate] = Field(default_factory=list)
    triage_notes: list[str] = Field(default_factory=list)


class DataModelBundle(BaseModel):
    """Persisted project data ledger (03b_data_model.json)."""

    data_points: list[DataPoint] = Field(default_factory=list)
    data_requirements: list[DataRequirement] = Field(default_factory=list)
