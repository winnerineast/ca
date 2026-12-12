"""FastMCP stdio server exposing Consultant Agent (ca) deterministic tools."""

from __future__ import annotations

from pathlib import Path
from typing import Any

from fastmcp import FastMCP

from ca.delivery import export_delivery_bundle
from ca.ingest import BM25EvidenceStore, ingest_paths
from ca.qa import audit_pptx_geometry, render_previews, validate_ooxml_package
from ca.render import apply_slide_patches, inspect_template, render_deck
from ca.schemas.data_model import DataModelBundle, DecisionAudit
from ca.schemas.project import EngagementMode, IntakeSummary, RequirementBrief
from ca.schemas.qa import AuditReport, SlidePatch
from ca.schemas.slide_card import SlideCard
from ca.schemas.storyline import StorylineOutline
from ca.state import ConsultingLinter, ProjectStore

mcp = FastMCP(
    "consultant_agent",
    instructions=(
        "Consultant Agent (ca) deterministic engine for English-only presentation architecture, "
        "multi-source EV-xxx evidence ingestion, PEI L3 native OOXML rendering, atomic JSON Patch, "
        "geometry/preview QA, and co-source delivery bundles."
    ),
)


def _store(workspace_dir: str, project_id: str) -> ProjectStore:
    return ProjectStore(workspace_dir=workspace_dir, project_id=project_id)


@mcp.tool()
def ca_init_project(
    workspace_dir: str,
    project_id: str,
    topic: str = "",
    fast_lane_mode: bool = False,
) -> dict[str, Any]:
    """Initialize or resume a project under <workspace_dir>/.ca/<project_id>/ and run input triage."""
    store = _store(workspace_dir, project_id)
    state = store.init_project(topic=topic, fast_lane_mode=fast_lane_mode)
    ev_store = BM25EvidenceStore(store.evidence_dir)
    ev_stats = ev_store.stats()

    input_mode = "sparse_prompt"
    if ev_stats["total"] > 0:
        input_mode = "mixed_bundle"

    missing_context: list[str] = []
    if not state.gates.get("brief") or not state.gates["brief"].approved:
        missing_context.extend(
            [
                "Target audience persona & decision granularity",
                "Primary decision ask",
                "Presentation duration & target slide count",
                "Scenario mode (consulting / pitch / course / academic)",
                "Corporate .pptx template path (optional; defaults to 16:9 English MBB master)",
            ]
        )

    intake = IntakeSummary(
        project_id=store.project_id,
        input_mode=input_mode,
        evidence_count=ev_stats["total"],
        missing_context=missing_context,
        recommended_questions=[
            "Who is the primary decision-maker (Board, CFO, CTO, Operator, or Academic)?",
            "What single decision or approval must this deck secure?",
            "What is the target duration (minutes) and slide budget?",
            "Should we apply a specific corporate .pptx Slide Master or use the built-in MBB master?",
        ],
    )
    store.save_intake(intake)

    return {
        "project_id": store.project_id,
        "project_root": str(store.root),
        "state": state.model_dump(mode="json"),
        "intake": intake.model_dump(mode="json"),
    }


@mcp.tool()
def ca_ingest(
    workspace_dir: str,
    project_id: str,
    paths: list[str],
) -> dict[str, Any]:
    """Ingest heterogeneous files or directories (.pptx, .eml, .msg, .zip, .docx, .pdf, .xlsx, .csv, .md) into EV-xxx store."""
    store = _store(workspace_dir, project_id)
    store.init_project()
    ev_store = BM25EvidenceStore(store.evidence_dir)
    summary = ingest_paths(ev_store, paths=paths, assets_dir=store.assets_dir)

    state = store.load_state()
    state.evidence_count = summary.total_evidence_items
    store.save_state(state)

    intake = store.load_intake() or IntakeSummary(project_id=store.project_id)
    intake.ingested_files = sorted(set(intake.ingested_files + summary.files_processed))
    intake.evidence_count = summary.total_evidence_items
    intake.input_mode = (
        "existing_deck_refactor"
        if any(f.lower().endswith(".pptx") for f in intake.ingested_files) and len(intake.ingested_files) == 1
        else "mixed_bundle"
    )
    store.save_intake(intake)
    return summary.model_dump(mode="json")


@mcp.tool()
def ca_search_evidence(
    workspace_dir: str,
    project_id: str,
    query: str,
    top_k: int = 8,
    source_type: str | None = None,
    source_file: str | None = None,
) -> dict[str, Any]:
    """Search the project EV-xxx evidence store using BM25 and optional metadata filters."""
    store = _store(workspace_dir, project_id)
    ev_store = BM25EvidenceStore(store.evidence_dir)
    hits = ev_store.search(
        query=query,
        top_k=top_k,
        source_type=source_type,
        source_file=source_file,
    )
    return {
        "query": query,
        "count": len(hits),
        "items": [h.model_dump(mode="json") for h in hits],
    }


@mcp.tool()
def ca_inspect_template(
    workspace_dir: str,
    project_id: str,
    template_path: str | None = None,
) -> dict[str, Any]:
    """Inspect a custom corporate .pptx or built-in English MBB Slide Master and save template_profile.json."""
    store = _store(workspace_dir, project_id)
    store.init_project()
    profile = inspect_template(template_path)
    profile_dict = profile.model_dump(mode="json")
    store.save_template_profile(profile_dict)

    state = store.load_state()
    state.template_path = profile.template_path
    store.save_state(state)
    return profile_dict


@mcp.tool()
def ca_save_brief(
    workspace_dir: str,
    project_id: str,
    brief: dict[str, Any],
    fast_lane: bool = False,
) -> dict[str, Any]:
    """Save and validate Hard Stop 1 RequirementBrief (02_brief.json). Set approved_by_user=True after user confirmation."""
    store = _store(workspace_dir, project_id)
    store.init_project()
    parsed = RequirementBrief.model_validate(brief)
    state = store.save_brief(parsed, fast_lane=fast_lane)
    return {
        "locked": state.gates["brief"].approved,
        "phase": state.phase.value,
        "brief": parsed.model_dump(mode="json"),
    }


@mcp.tool()
def ca_save_storyline(
    workspace_dir: str,
    project_id: str,
    storyline: dict[str, Any],
    fast_lane: bool = False,
) -> dict[str, Any]:
    """Validate StorylineOutline with ConsultingLinter + Ghost Deck Test and lock Hard Stop 2 when approved."""
    store = _store(workspace_dir, project_id)
    parsed = StorylineOutline.model_validate(storyline)
    linter = ConsultingLinter()
    lint_report = linter.lint_storyline(parsed)
    state = store.save_storyline(parsed, fast_lane=fast_lane)
    return {
        "locked": state.gates["storyline"].approved,
        "phase": state.phase.value,
        "lint_report": lint_report.model_dump(mode="json"),
        "ghost_deck_narrative": parsed.ghost_deck_narrative,
    }


@mcp.tool()
def ca_save_decision_audit(
    workspace_dir: str,
    project_id: str,
    audit: dict[str, Any],
) -> dict[str, Any]:
    """Save Step 2b pre-slide DecisionAudit (02b_decision_audit.json) testing constraints, alternatives, and gates."""
    store = _store(workspace_dir, project_id)
    parsed = DecisionAudit.model_validate(audit)
    state = store.save_decision_audit(parsed)
    return {
        "decision_audit_completed": state.decision_audit_completed,
        "holds_in_stress_case": parsed.holds_in_stress_case,
        "gate_count": len(parsed.decision_gates),
        "audit": parsed.model_dump(mode="json"),
    }


@mcp.tool()
def ca_save_data_model(
    workspace_dir: str,
    project_id: str,
    data_model: dict[str, Any],
) -> dict[str, Any]:
    """Save zero-fabrication DataPoint ledger & DataRequirements (03b_data_model.json) and lint formulas/placeholders."""
    store = _store(workspace_dir, project_id)
    parsed = DataModelBundle.model_validate(data_model)
    brief = store.load_brief()
    mode = brief.engagement_mode if brief else EngagementMode.DECK_DETAILED
    linter = ConsultingLinter()
    lint_report = linter.lint_data_model(parsed, engagement_mode=mode)
    store.save_data_model(parsed)
    open_placeholders = [
        dp.dp_id for dp in parsed.data_points if dp.placeholder or dp.value == "?"
    ]
    return {
        "data_point_count": len(parsed.data_points),
        "data_requirement_count": len(parsed.data_requirements),
        "open_placeholder_ids": open_placeholders,
        "lint_report": lint_report.model_dump(mode="json"),
    }


@mcp.tool()
def ca_save_slide_cards(
    workspace_dir: str,
    project_id: str,
    cards: list[dict[str, Any]],
    fast_lane: bool = False,
) -> dict[str, Any]:
    """Save 8-field SlideCards + SpeakerTracks (04_slide_cards.json) and run English ConsultingLinter."""
    store = _store(workspace_dir, project_id)
    parsed_cards = [SlideCard.model_validate(c) for c in cards]
    brief = store.load_brief()
    data_model = store.load_data_model()
    decision_audit = store.load_decision_audit()
    linter = ConsultingLinter()
    lint_report = linter.lint_slide_cards(
        parsed_cards,
        brief=brief,
        data_model=data_model,
        decision_audit=decision_audit,
    )
    state = store.save_slide_cards(parsed_cards, fast_lane=fast_lane)
    return {
        "saved_count": len(parsed_cards),
        "phase": state.phase.value,
        "lint_report": lint_report.model_dump(mode="json"),
    }


@mcp.tool()
def ca_render_deck(
    workspace_dir: str,
    project_id: str,
    output_name: str = "deck.pptx",
    theme: str | None = None,
    fast_lane: bool = False,
) -> dict[str, Any]:
    """Render 100% native editable PEI L3 .pptx after enforcing Hard Stop 1 & Hard Stop 2 gates."""
    store = _store(workspace_dir, project_id)
    state = store.require_gates_for_render(fast_lane=fast_lane)
    cards = store.load_slide_cards()
    if not cards:
        raise ValueError("No SlideCards found. Call ca_save_slide_cards before rendering.")

    brief = store.load_brief()
    data_model = store.load_data_model()
    ev_store = BM25EvidenceStore(store.evidence_dir)
    out_file = store.root / (output_name if output_name.endswith(".pptx") else f"{output_name}.pptx")
    effective_theme = theme or state.theme
    pptx_path, elem_map = render_deck(
        cards=cards,
        output_path=out_file,
        brief=brief,
        template_path=state.template_path,
        evidence_store=ev_store,
        theme=effective_theme,
        data_model=data_model,
    )
    if theme:
        state.theme = theme
        store.save_state(state)
    ok, errs = validate_ooxml_package(pptx_path)
    store.mark_rendered(pptx_path)
    return {
        "pptx_path": str(pptx_path),
        "theme": effective_theme,
        "ooxml_valid": ok,
        "ooxml_errors": errs,
        "slide_count": len(cards),
        "element_map": elem_map,
    }


@mcp.tool()
def ca_audit_and_preview(
    workspace_dir: str,
    project_id: str,
    pptx_path: str | None = None,
    render_images: bool = True,
) -> dict[str, Any]:
    """Run OOXML integrity check, Layer-1 geometry/Latin overflow audit, and Layer-2 PNG + Contact Sheet rendering."""
    store = _store(workspace_dir, project_id)
    state = store.load_state()
    target = Path(pptx_path or state.latest_pptx_path or "").resolve()
    if not target.exists():
        raise FileNotFoundError(f"PPTX file not found: {target}")

    ok, errs = validate_ooxml_package(target)
    issues = audit_pptx_geometry(target)

    pngs: list[str] = []
    contact_sheet: str | None = None
    backend = "skipped"
    if render_images:
        pngs, contact_sheet, backend = render_previews(target, store.previews_dir)

    if ok and not any(i.severity.value == "error" for i in issues):
        store.mark_qa_passed()

    report = AuditReport(
        pptx_path=str(target),
        ooxml_valid=ok,
        ooxml_errors=errs,
        issues=issues,
        slide_png_paths=pngs,
        contact_sheet_path=contact_sheet,
        preview_backend=backend,
    )
    return report.model_dump(mode="json")


@mcp.tool()
def ca_patch_slide(
    workspace_dir: str,
    project_id: str,
    patches: list[dict[str, Any]],
    pptx_path: str | None = None,
) -> dict[str, Any]:
    """Apply deterministic atomic JSON Patch edits to a .pptx by slide_id and ca_id."""
    store = _store(workspace_dir, project_id)
    state = store.load_state()
    target = Path(pptx_path or state.latest_pptx_path or "").resolve()
    parsed_patches = [SlidePatch.model_validate(p) for p in patches]
    cards = {c.slide_id: c for c in store.load_slide_cards()}
    brief = store.load_brief()
    ev_store = BM25EvidenceStore(store.evidence_dir)

    updated_path, backup_path, log = apply_slide_patches(
        pptx_path=target,
        patches=parsed_patches,
        backup_dir=store.backups_dir,
        cards_by_id=cards,
        brief=brief,
        evidence_store=ev_store,
        template_path=state.template_path,
    )
    ok, errs = validate_ooxml_package(updated_path)
    issues = audit_pptx_geometry(updated_path)
    return {
        "pptx_path": str(updated_path),
        "backup_path": str(backup_path) if backup_path else None,
        "applied": log,
        "ooxml_valid": ok,
        "ooxml_errors": errs,
        "remaining_issues": [i.model_dump(mode="json") for i in issues],
    }


@mcp.tool()
def ca_export_delivery(
    workspace_dir: str,
    project_id: str,
    pptx_path: str | None = None,
    qa_findings: str | None = None,
    output_dir: str | None = None,
) -> dict[str, Any]:
    """Export final .pptx, speaker_script.md, executive_qa.md, and traceability_matrix.md."""
    store = _store(workspace_dir, project_id)
    state = store.load_state()
    target = Path(pptx_path or state.latest_pptx_path or "").resolve()
    manifest = export_delivery_bundle(
        store=store,
        pptx_path=target,
        qa_findings=qa_findings,
        output_dir=output_dir,
    )
    return manifest.model_dump(mode="json")
