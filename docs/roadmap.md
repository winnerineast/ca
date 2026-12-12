# Consultant Agent (`ca`) — Development Roadmap

> **Document Status**: Baseline v0.1 | **Last Updated**: 2026-12-12 | **Target Stack**: Python `>=3.12` (`uv`), FastMCP, AGY & Claude Code

---

## 1. Release Strategy Overview

`ca` is delivered in three disciplined phases so that a complete, production-usable English consulting workflow lands rapidly in `v0.1`, followed by richer consulting charts/template fidelity in `v0.2` and dynamic graph knowledge bases in `v0.3`:

| Release | Theme | Core Outcome |
| :--- | :--- | :--- |
| **`v0.1` (MVP)** | Full Single-Project Consulting Loop + Dual-Host Integration | End-to-end 9-stage English pipeline inside Antigravity & Claude Code: format-routed ingestion (`EV-xxx`), dual Hard-Stop state machine, English Linter, built-in 16:9 MBB master + template inspector, PEI L3 native `.pptx` (`c:chart`, tables, diagrams, `notesSlides`), atomic JSON Patch, PowerPoint COM preview + Contact Sheet + `vlm-layout-critic`, `exec-qa-critic`, and 4-file delivery bundle. |
| **`v0.2`** | Visual & Template Fidelity Expansion | Advanced consulting charts (Marimekko, Gantt roadmaps, Harvey balls, custom waterfall callout connectors), deep theme/layout auto-mapping for complex corporate templates, and multi-round partner-review diff tracking. |
| **`v0.3`** | Dynamic Knowledge Graph & Enterprise Governance | Optional `ca[rag]` (`LightRAG` incremental dual-level graph + `RAGFlow` layout chunking), optional `ca[docling]` heavy PDF pipeline, isolated `MinerU` microservice adapter, and enforced user/project ACL filtering. |

---

## 2. `v0.1` MVP Milestone Plan (`M0`–`M6`)

### `M0`: English Documentation Suite & Design Sign-Off
- **Scope**: Establish aligned, strict English-only requirements, technical design, roadmap, and live progress tracker under `docs/`.
- **Deliverables**:
  - `docs/user_requirement.md`
  - `docs/design.md`
  - `docs/roadmap.md`
  - `docs/action_tracking.md`
- **Exit Criteria**: All 4 documents created, zero CJK characters/heuristics, explicit user approval to proceed to `M1`.

### `M1`: Python Scaffold, Typed Consulting Schemas, Gate State Machine & Linter
- **Scope**: Initialize the `uv` Python package and implement all strong consulting abstractions and deterministic rules.
- **Deliverables**:
  - `pyproject.toml` with permissive core dependencies (`uv sync` passes cleanly)
  - `src/ca/schemas/` (`project.py`, `storyline.py`, `slide_card.py`, `qa.py`)
  - `src/ca/state/store.py` (`.ca/<project_id>/` persistence + Hard Stop 1 & 2 locks)
  - `src/ca/state/linter.py` (Action Title checks, Ghost Deck builder, `UNVERIFIED_NUMBER` detector, density & 130-150 WPM pacing checks)
  - `tests/test_state_and_linter.py`
- **Exit Criteria**: Unit tests verify hard-gate blocking and deterministic rejection of generic noun titles, ungrounded numbers, and timing/density violations.

### `M2`: Format-Routed Ingestion & `EV-xxx` Evidence Store
- **Scope**: Build the deterministic multi-format ingestion pipeline and provenance index.
- **Deliverables**:
  - `src/ca/ingest/router.py` & `evidence_store.py` (`EV-xxx` records + BM25 search + `EvidenceIndex` interface)
  - `extractors/pptx_extractor.py` (`OpenDocKit` + `python-pptx` `notesSlides` double-check)
  - `extractors/email_archive_extractor.py` (`Kreuzberg` for `.eml`, `.msg`, `.zip`, `.7z`)
  - `extractors/document_extractor.py` (`OpenDocKit` for `.docx`/`.pdf` + figure asset extraction + optional `ca[docling]` hook)
  - `extractors/tabular_extractor.py` (`openpyxl` / `csv`) & `markdown_extractor.py` (H1/H2/H3 parent-child chunker)
  - `tests/test_ingest.py`
- **Exit Criteria**: Programmatic fixtures across `.pptx` (with notes & charts), `.eml`, `.docx`, `.xlsx`, and `.md` extract 100% structured content and deterministic `EV-xxx` locators with zero MIME leakage or dropped speaker notes.

### `M3`: Template Inspector, Built-in English MBB Master, PEI L3 Renderer & Atomic Patcher
- **Scope**: Implement template parsing, the default English consulting master, full native OOXML rendering, and surgical JSON Patch editing.
- **Deliverables**:
  - `src/ca/templates/build_mbb_master.py` + generated `mbb_default.pptx`
  - `src/ca/render/template_inspector.py`
  - `src/ca/render/ooxml_builder.py` (`ca_id` tagging, `Source:` footer, native `notesSlides`)
  - `src/ca/render/chart_builder.py` (embedded Excel `c:chart`: column, stacked, bar, line, combo, scatter, waterfall bridge)
  - `src/ca/render/table_builder.py`, `diagram_builder.py`, `svg_to_ooxml.py`
  - `src/ca/render/patcher.py` (9 atomic operations + snapshot backup)
  - `tests/test_render_and_patch.py`
- **Exit Criteria**: Rendered sample 6-slide deck opens cleanly in `python-pptx`, contains real embedded-Excel `c:chart` objects, native tables, tagged `ca_id` shapes, `Source:` footers, and `notesSlides`; `ca_patch_slide` modifies targeted elements without disturbing sibling coordinates.

### `M4`: OOXML Validator, Geometry Audit, Preview Renderer & Delivery Exporter
- **Scope**: Build dual-layer quality verification, visual rendering, Contact Sheet generation, and final delivery packaging.
- **Deliverables**:
  - `src/ca/qa/ooxml_validator.py`
  - `src/ca/qa/geometry_audit.py` (EMU overlap, clipping, Pillow Latin font-metric wrap overflow, missing title/footer checks)
  - `src/ca/qa/preview_renderer.py` (Windows PowerPoint COM with timeout & process cleanup + LibreOffice/`pypdfium2` fallback + `3xN` `contact_sheet.png`)
  - `src/ca/delivery/exporter.py` (`speaker_script.md`, `executive_qa.md`, `traceability_matrix.md`)
  - `tests/test_qa_and_preview.py`
- **Exit Criteria**: Intentional overlap/overflow fixtures trigger exact `AuditIssue` reports; Windows PowerPoint COM produces 1920x1080 PNGs and `contact_sheet.png` cleanly with zero orphaned `POWERPNT.EXE` processes.

### `M5`: FastMCP Server, CLI, 6 Skills, 2 Subagents & Dual-Host Plugin Packaging
- **Scope**: Wire the Python core into `FastMCP`, expose CLI parity, author all host skills/agents/commands/rules, and create dual-host installers.
- **Deliverables**:
  - `src/ca/mcp_server.py` (11 `ca_*` stdio tools) & `src/ca/cli.py`
  - `skills/` (`ca-deck-orchestrator`, `ca-storyline`, `ca-md-to-slides`, `ca-visual-design`, `ca-speaker-notes`, `ca-deck-polisher`)
  - `agents/` (`vlm-layout-critic.md`, `exec-qa-critic.md`)
  - AGY manifests (`plugin.json`, `mcp_config.json`, `rules/AGENTS.md`)
  - CC manifests (`.claude-plugin/plugin.json`, `.mcp.json`, `commands/deck.md`, `commands/patch.md`, `commands/review.md`)
  - `scripts/install.ps1` & `scripts/uninstall.ps1`
  - `tests/test_mcp_server.py`
- **Exit Criteria**: MCP client smoke tests pass for all 11 tools; end-to-end pipeline produces full 4-file delivery bundle.

### `M6`: Full Test Verification, Local Installation & Real PowerPoint Sign-Off
- **Scope**: Run full regression tests, install locally into AGY & Claude Code, and perform real PowerPoint + end-to-end host verification.
- **Deliverables**:
  - Full `uv run pytest -v` green run
  - Local registration in `~/.gemini/config/plugins/consultant-agent/` and `~/.claude/`
  - Real Microsoft PowerPoint inspection (editable Excel charts, Latin typography, `notesSlides`)
  - Live AGY end-to-end test run (sparse hint + mixed inputs -> Hard Stop 1 -> Hard Stop 2 -> VLM Contact Sheet review -> atomic patch -> Q&A bundle)
  - Walkthrough artifact summarizing verified outcomes
- **Exit Criteria**: All automated and manual acceptance checks pass.

---

## 3. Post-MVP Roadmap (`v0.2` & `v0.3`)

### `v0.2` — `hire-your-mck` Synthesis: Zero-Fabrication Data, Paired Excel Databook, 7 Themes & 26+ Archetypes (`M7`–`M11`)
- **`M7` (Docs, `DataPoint` / `DecisionAudit` Schemas & Linter)**: Update `docs/`, add `data_model.py`, `EngagementMode`, `ThemeName`, `DecisionAudit`, and formula/placeholder/conclusion-variety Linter checks.
- **`M8` (Paired Per-Slide Excel Source Workbook)**: Build `src/ca/delivery/xlsx_databook.py` (`Index`, live-formula `Calculations`, per-slide audit sheets with `MISSING (?)` rows) integrated into `ca_export_delivery`.
- **`M9` (7 Themes + 14 Empirical OOXML Archetypes + `?` Sticker)**: Add `themes.py`, `archetypes_builder.py` (Harvey balls, heatmap, bar-table, dumbbell, Marimekko, donut grid, from-to, issue tree, calculation bridge, tornado estimate model, numbered levers, case example, Gantt roadmap, initiative one-pager), and `ILLUSTRATIVE — DATA NEEDED` badges.
- **`M10` (13 MCP Tools + 3-Checkpoint MCQ Skills Upgrade)**: Add `ca_save_decision_audit` and `ca_save_data_model`, upgrade skills with 3 MCQ checkpoints, Zelazny routing, and `exec-qa-critic` Step 2b mode, and bump version to `0.2.0`.
- **`M11` (Tests, v0.2 Detailed & Skeleton Demos, Re-install & Sign-off)**: Verify all unit/E2E tests, zero CJK violations, clean PowerPoint COM rendering across all new archetypes, and reinstall into AGY & Claude Code.

### `v0.3` — Dynamic Knowledge Graph & Enterprise Governance
- **Incremental Graph RAG (`ca[rag]`)**: Implement `LightRAG` adapter behind `EvidenceIndex` for persistent cross-project entity/relationship synthesis as client emails and interview transcripts accumulate.
- **Heavy Document & Isolated OCR (`ca[docling]` & Microservice Hook)**: First-class optional `Docling` routing for complex multi-column PDFs and an optional external HTTP adapter for isolated `MinerU` services (preserving AGPL boundary).
- **Enforced ACL Isolation**: Bind `EvidenceIndex` queries to explicit project/user ACL claims and emit verifiable audit logs.

---

## 4. Milestone Dependency Graph

```mermaid
flowchart LR
    M0["M0: English Docs & Sign-off"] --> M1["M1: Schemas, State & Linter"]
    M1 --> M2["M2: Format-Routed Ingestion"]
    M1 --> M3["M3: MBB Master, OOXML & Patcher"]
    M2 --> M4["M4: Audit, Preview & Exporter"]
    M3 --> M4
    M4 --> M5["M5: FastMCP, Skills & Dual-Host Plugin"]
    M5 --> M6["M6: Full E2E Tests & Local Install"]
    M6 --> V02["v0.2: Advanced Charts & Template Mapping"]
    V02 --> V03["v0.3: LightRAG, Docling & ACL Governance"]
```
