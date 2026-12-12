"""Typer CLI mirroring all 11 Consultant Agent MCP tools plus `ca mcp`."""

from __future__ import annotations

import json
from pathlib import Path

import typer
from rich import print_json

from ca.mcp_server import (
    ca_audit_and_preview,
    ca_export_delivery,
    ca_ingest,
    ca_init_project,
    ca_inspect_template,
    ca_patch_slide,
    ca_render_deck,
    ca_save_brief,
    ca_save_data_model,
    ca_save_decision_audit,
    ca_save_slide_cards,
    ca_save_storyline,
    ca_search_evidence,
)
from ca.mcp_server import mcp as mcp_server
from ca.templates.build_mbb_master import build_mbb_master

app = typer.Typer(
    name="ca",
    help="Consultant Agent CLI and stdio MCP server.",
    no_args_is_help=True,
)


def _emit(payload: dict) -> None:
    print_json(data=payload)


@app.command()
def mcp() -> None:
    """Start the Consultant Agent FastMCP server over stdio."""
    mcp_server.run(transport="stdio", show_banner=False)


@app.command("build-master")
def build_master(output: str | None = typer.Option(None, help="Optional target .pptx path.")) -> None:
    """Generate the built-in 16:9 English MBB default Slide Master."""
    out = build_mbb_master(output)
    _emit({"template_path": str(out)})


@app.command()
def init(
    project_id: str = typer.Argument(..., help="Project slug ID."),
    workspace: str = typer.Option(".", help="Workspace root directory."),
    topic: str = typer.Option("", help="Initial presentation topic."),
    fast_lane: bool = typer.Option(False, help="Enable fast-lane gate bypass."),
) -> None:
    """Initialize or resume a project."""
    _emit(ca_init_project(workspace, project_id, topic=topic, fast_lane_mode=fast_lane))


@app.command()
def ingest(
    project_id: str = typer.Argument(..., help="Project slug ID."),
    paths: list[str] = typer.Argument(..., help="Files or directories to ingest."),
    workspace: str = typer.Option(".", help="Workspace root directory."),
) -> None:
    """Ingest mixed materials into the EV-xxx evidence store."""
    _emit(ca_ingest(workspace, project_id, paths))


@app.command()
def search(
    project_id: str = typer.Argument(..., help="Project slug ID."),
    query: str = typer.Argument(..., help="Search query."),
    workspace: str = typer.Option(".", help="Workspace root directory."),
    top_k: int = typer.Option(8, help="Maximum evidence items to return."),
) -> None:
    """Search ingested evidence items."""
    _emit(ca_search_evidence(workspace, project_id, query, top_k=top_k))


@app.command("inspect-template")
def inspect_tpl(
    project_id: str = typer.Argument(..., help="Project slug ID."),
    template_path: str | None = typer.Option(None, help="Path to custom corporate .pptx."),
    workspace: str = typer.Option(".", help="Workspace root directory."),
) -> None:
    """Inspect a Slide Master template."""
    _emit(ca_inspect_template(workspace, project_id, template_path))


@app.command("save-brief")
def save_brief_cmd(
    project_id: str = typer.Argument(..., help="Project slug ID."),
    json_file: Path = typer.Argument(..., help="Path to brief JSON file."),
    workspace: str = typer.Option(".", help="Workspace root directory."),
    fast_lane: bool = typer.Option(False),
) -> None:
    """Save RequirementBrief JSON."""
    payload = json.loads(json_file.read_text(encoding="utf-8"))
    _emit(ca_save_brief(workspace, project_id, payload, fast_lane=fast_lane))


@app.command("save-storyline")
def save_storyline_cmd(
    project_id: str = typer.Argument(..., help="Project slug ID."),
    json_file: Path = typer.Argument(..., help="Path to storyline JSON file."),
    workspace: str = typer.Option(".", help="Workspace root directory."),
    fast_lane: bool = typer.Option(False),
) -> None:
    """Save StorylineOutline JSON."""
    payload = json.loads(json_file.read_text(encoding="utf-8"))
    _emit(ca_save_storyline(workspace, project_id, payload, fast_lane=fast_lane))


@app.command("save-cards")
def save_cards_cmd(
    project_id: str = typer.Argument(..., help="Project slug ID."),
    json_file: Path = typer.Argument(..., help="Path to slide cards JSON array."),
    workspace: str = typer.Option(".", help="Workspace root directory."),
    fast_lane: bool = typer.Option(False),
) -> None:
    """Save SlideCard JSON array."""
    payload = json.loads(json_file.read_text(encoding="utf-8"))
    _emit(ca_save_slide_cards(workspace, project_id, payload, fast_lane=fast_lane))


@app.command("save-audit")
def save_audit_cmd(
    project_id: str = typer.Argument(..., help="Project slug ID."),
    json_file: Path = typer.Argument(..., help="Path to DecisionAudit JSON file."),
    workspace: str = typer.Option(".", help="Workspace root directory."),
) -> None:
    """Save Step 2b DecisionAudit JSON."""
    payload = json.loads(json_file.read_text(encoding="utf-8"))
    _emit(ca_save_decision_audit(workspace, project_id, payload))


@app.command("save-data-model")
def save_data_model_cmd(
    project_id: str = typer.Argument(..., help="Project slug ID."),
    json_file: Path = typer.Argument(..., help="Path to DataModelBundle JSON file."),
    workspace: str = typer.Option(".", help="Workspace root directory."),
) -> None:
    """Save DataPoint & DataRequirement JSON."""
    payload = json.loads(json_file.read_text(encoding="utf-8"))
    _emit(ca_save_data_model(workspace, project_id, payload))


@app.command()
def render(
    project_id: str = typer.Argument(..., help="Project slug ID."),
    workspace: str = typer.Option(".", help="Workspace root directory."),
    output_name: str = typer.Option("deck.pptx", help="Output filename inside .ca/<id>/."),
    theme: str | None = typer.Option(None, help="Theme: navy, crimson, forest, mono, vivid, slate, terracotta."),
    fast_lane: bool = typer.Option(False),
) -> None:
    """Render native PEI L3 .pptx deck."""
    _emit(ca_render_deck(workspace, project_id, output_name=output_name, theme=theme, fast_lane=fast_lane))


@app.command()
def audit(
    project_id: str = typer.Argument(..., help="Project slug ID."),
    workspace: str = typer.Option(".", help="Workspace root directory."),
    pptx_path: str | None = typer.Option(None, help="Optional external .pptx path."),
    no_images: bool = typer.Option(False, help="Skip PNG/Contact Sheet rendering."),
) -> None:
    """Audit geometry and render PNG previews."""
    _emit(ca_audit_and_preview(workspace, project_id, pptx_path=pptx_path, render_images=not no_images))


@app.command()
def patch(
    project_id: str = typer.Argument(..., help="Project slug ID."),
    patches_file: Path = typer.Argument(..., help="JSON file containing list of SlidePatch objects."),
    workspace: str = typer.Option(".", help="Workspace root directory."),
    pptx_path: str | None = typer.Option(None, help="Optional target .pptx path."),
) -> None:
    """Apply atomic SlidePatch edits."""
    payload = json.loads(patches_file.read_text(encoding="utf-8"))
    _emit(ca_patch_slide(workspace, project_id, payload, pptx_path=pptx_path))


@app.command()
def export(
    project_id: str = typer.Argument(..., help="Project slug ID."),
    workspace: str = typer.Option(".", help="Workspace root directory."),
    pptx_path: str | None = typer.Option(None, help="Optional source .pptx path."),
    qa_file: Path | None = typer.Option(None, help="Optional executive Q&A markdown file."),
    output_dir: str | None = typer.Option(None, help="Optional output deliverables directory."),
) -> None:
    """Export 4-file consulting delivery bundle."""
    qa_text = qa_file.read_text(encoding="utf-8") if qa_file and qa_file.exists() else None
    _emit(
        ca_export_delivery(
            workspace,
            project_id,
            pptx_path=pptx_path,
            qa_findings=qa_text,
            output_dir=output_dir,
        )
    )
