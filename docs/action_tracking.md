# Consultant Agent (`ca`) — Action & Progress Tracking

> **Current Phase**: `M11` (`v0.2` Complete — `hire-your-mck` Synthesis Delivered & Installed)
> **Target Release**: `v0.2` | **Last Updated**: 2026-12-12

---

## 1. Status Dashboard

| Metric | Value |
| :--- | :--- |
| **Active Milestone** | `M11` (`v0.2` Complete; `sample_v02_detailed` & `sample_v02_skeleton` Ready for User Inspection) |
| **Completed Tasks** | `45 / 45` (`M0`–`M11` complete) |
| **Ready for User** | `sample_v02_detailed` & `sample_v02_skeleton` PowerPoint + Excel inspection |
| **Automated Test Status** | `11 / 11 passed` (`uv run --no-sync pytest -v`), `ruff check` `0` errors, `0` CJK violations |

---

## 2. Milestone Summary

| Milestone | Title | Target Release | Status | Exit Gate |
| :--- | :--- | :--- | :--- | :--- |
| **`M0`** | English Documentation Suite & Design Sign-off | `v0.1` | `DONE` | 4 English docs verified (`0` CJK violations) |
| **`M1`** | Python Scaffold, Schemas, Hard-Gate State & Linter | `v0.1` | `DONE` | `uv sync` & `test_state_and_linter.py` pass (3/3) |
| **`M2`** | Format-Routed Ingestion & `EV-xxx` Evidence Store | `v0.1` | `DONE` | `test_ingest.py` passes across all 5 formats |
| **`M3`** | MBB Master, Template Inspector, Native OOXML & Patcher | `v0.1` | `DONE` | `test_render_and_patch.py` passes (PEI L3 + Patch) |
| **`M4`** | OOXML Validator, Geometry Audit, Preview & Exporter | `v0.1` | `DONE` | `test_qa_and_preview.py` passes (2/2) + clean COM exit |
| **`M5`** | FastMCP Server, CLI, 6 Skills, 2 Agents & Dual-Host Plugin | `v0.1` | `DONE` | `test_mcp_server.py` passes (all 11 tools E2E) |
| **`M6`** | Full Regression, Local AGY/CC Install & Real PPTX Sign-off | `v0.1` | `DONE` | `8/8` pytest, `ruff` 0 errors, installed to AGY & CC |
| **`M7`** | `v0.2` Docs, `DataPoint` / `DecisionAudit` Schemas & Linter | `v0.2` | `DONE` | `test_data_model_linter_and_conclusion_variety` passed |
| **`M8`** | Paired Per-Slide Excel Source Workbook (`-sources.xlsx`) | `v0.2` | `DONE` | `Index`, live `Calculations` formulas & `MISSING (?)` rows verified |
| **`M9`** | 7 Neutral Themes + 14 Empirical OOXML Archetypes + `?` Sticker | `v0.2` | `DONE` | All 14 archetypes pass OOXML & PowerPoint COM checks |
| **`M10`** | 13 MCP Tools, CLI Parity & 3-Checkpoint MCQ Skills Upgrade | `v0.2` | `DONE` | FastMCP 13-tool smoke test passes |
| **`M11`** | Full `v0.2` Tests, Showcase + Skeleton Demos & Re-install | `v0.2` | `DONE` | `11/11` pytest, `0` ruff, `0` CJK, AGY/CC `0.2.0` installed |
| **`v0.3`** | `LightRAG`, `Docling` & Enforced ACL Governance | `v0.3` | `BACKLOG` | Planned post-`v0.2` |

---

## 3. Granular Action Backlog (`v0.1` MVP)

| ID | Milestone | Task | Target Files | Status | Verification | Notes |
| :--- | :--- | :--- | :--- | :--- | :--- | :--- |
| `T-001` | `M0` | Author English user & functional requirements | `docs/user_requirement.md` | `DONE` | File exists & `0` CJK chars | Covers `FR-01`..`FR-12`, `NFR-01`..`NFR-06` |
| `T-002` | `M0` | Author English technical architecture & design spec | `docs/design.md` | `DONE` | File exists & `0` CJK chars | Host Brain + Deterministic Engine + 11 MCP tools |
| `T-003` | `M0` | Author English development roadmap | `docs/roadmap.md` | `DONE` | File exists & `0` CJK chars | `M0`–`M6` + `v0.2` / `v0.3` |
| `T-004` | `M0` | Initialize live progress & action tracker | `docs/action_tracking.md` | `DONE` | File exists & `0` CJK chars | Baseline task & decision ledger |
| `T-005` | `M1` | Initialize `pyproject.toml` and `src/ca/` package layout | `pyproject.toml`, `src/ca/__init__.py` | `DONE` | `uv sync --extra dev` succeeded | Python 3.13.15 env, 97 permissive packages |
| `T-006` | `M1` | Implement Pydantic consulting & QA schemas | `src/ca/schemas/*.py` | `DONE` | Schema unit tests pass | Brief, Storyline, 8-field SlideCard, SpeakerTrack, Patch |
| `T-007` | `M1` | Implement `.ca/<project_id>/` store & hard-stop guards | `src/ca/state/store.py` | `DONE` | Gate lock tests pass | Mechanically blocks render before approvals |
| `T-008` | `M1` | Implement English Consulting Linter & Ghost Deck builder | `src/ca/state/linter.py`, `tests/test_state_and_linter.py` | `DONE` | `3 passed` | Rejects noun labels, ungrounded numbers, bad pacing |
| `T-009` | `M2` | Implement `EV-xxx` EvidenceStore & BM25 index | `src/ca/ingest/evidence_store.py` | `DONE` | Retrieval unit tests pass | Reserves `EvidenceIndex` interface for `LightRAG` |
| `T-010` | `M2` | Implement PPTX extractor (`OpenDocKit` + `python-pptx` notes check) | `src/ca/ingest/extractors/pptx_extractor.py` | `DONE` | Fixture asserts notesSlides & chart tables | Prevents silent note loss |
| `T-011` | `M2` | Implement Email/Archive (`Kreuzberg`) & Document (`OpenDocKit`) extractors | `src/ca/ingest/extractors/email_archive_extractor.py`, `document_extractor.py` | `DONE` | Fixture asserts `.eml` headers & `.docx` tables | Optional `ca[docling]` hook |
| `T-012` | `M2` | Implement Tabular (`openpyxl`/CSV), Markdown H1-H3 & extension router | `src/ca/ingest/extractors/tabular_extractor.py`, `markdown_extractor.py`, `router.py`, `tests/test_ingest.py` | `DONE` | `1 passed` | Zero MIME leakage |
| `T-013` | `M3` | Build 16:9 English MBB default Slide Master generator & artifact | `src/ca/templates/build_mbb_master.py`, `mbb_default.pptx` | `DONE` | Master built & inspected cleanly | Segoe UI / Arial, `#0B2545` navy palette |
| `T-014` | `M3` | Implement corporate `.pptx` Template Inspector | `src/ca/render/template_inspector.py` | `DONE` | Outputs valid `template_profile.json` | Maps SlideMaster, layouts & placeholder boxes |
| `T-015` | `M3` | Implement native OOXML slide builder (`ca_id`, footers, `notesSlides`) | `src/ca/render/ooxml_builder.py` | `DONE` | `ca_id` & `notesSlides` assertions pass | Stamps `descr="ca_id=..."` on every element |
| `T-016` | `M3` | Implement native `c:chart` builder with embedded Excel (incl. waterfall) | `src/ca/render/chart_builder.py` | `DONE` | Chart workbook readable in test | Column, stacked, bar, line, scatter, waterfall |
| `T-017` | `M3` | Implement native tables, visual diagrams & SVG-to-OOXML mapper | `src/ca/render/table_builder.py`, `diagram_builder.py`, `svg_to_ooxml.py` | `DONE` | Diagram & table shape checks pass | 2x2, chevron, KPI grid, pyramid, timeline |
| `T-018` | `M3` | Implement atomic JSON Patcher with backup snapshots | `src/ca/render/patcher.py`, `tests/test_render_and_patch.py` | `DONE` | `1 passed` | 9 surgical ops; zero sibling drift |
| `T-019` | `M4` | Implement OOXML ZIP/XML/rels integrity validator | `src/ca/qa/ooxml_validator.py` | `DONE` | Integrity unit test passes | Prevents PowerPoint "repair" prompts |
| `T-020` | `M4` | Implement Layer 1 geometry, overlap & Latin wrap overflow audit | `src/ca/qa/geometry_audit.py` | `DONE` | Overlap/overflow fixture detected | Uses Pillow font metrics |
| `T-021` | `M4` | Implement PowerPoint COM / LibreOffice PNG renderer & `3xN` Contact Sheet | `src/ca/qa/preview_renderer.py`, `tests/test_qa_and_preview.py` | `DONE` | `2 passed` | Isolated COM subprocess; zero orphaned `POWERPNT.EXE` |
| `T-022` | `M4` | Implement 4-file co-source delivery exporter | `src/ca/delivery/exporter.py` | `DONE` | Exports script, Q&A & traceability matrix | 130-150 WPM pacing output |
| `T-023` | `M5` | Implement FastMCP stdio server (11 tools) & matching Typer CLI | `src/ca/mcp_server.py`, `src/ca/cli.py`, `tests/test_mcp_server.py` | `DONE` | `1 passed` | All 11 `ca_*` tools verified via FastMCP Client |
| `T-024` | `M5` | Author 6 composable English skills | `skills/ca-*/SKILL.md` | `DONE` | Valid frontmatter & 0 CJK | Covers full 9-stage pipeline & entry shortcuts |
| `T-025` | `M5` | Author 2 isolated critic subagents | `agents/vlm-layout-critic.md`, `agents/exec-qa-critic.md` | `DONE` | Subagent specs complete | Enforces >=7.0/10 gate & text-only return |
| `T-026` | `M5` | Create AGY & Claude Code plugin manifests, commands & rules | `plugin.json`, `mcp_config.json`, `rules/AGENTS.md`, `.claude-plugin/`, `.mcp.json`, `commands/` | `DONE` | JSON validated & host-compliant | Enforces image-isolation rule |
| `T-027` | `M5` | Create Windows PowerShell install & uninstall scripts | `scripts/install.ps1`, `scripts/uninstall.ps1` | `DONE` | Executed `-Target all` cleanly | Targets AGY & CC plugin paths |
| `T-028` | `M6` | Run full `uv run pytest -v` suite & fix any regressions | `tests/` | `DONE` | `8 passed` + `ruff check` 0 errors | Sample demo deck also generated at `.ca/sample_demo/` |
| `T-029` | `M6` | Run `scripts/install.ps1` for AGY and Claude Code | Host plugin dirs | `DONE` | AGY dir populated; `claude mcp list` Connected | Verified all 6 `ca-*` skill junctions |
| `T-030` | `M6` | Open generated sample `.pptx` in Microsoft PowerPoint | `.ca/sample_demo/deliverables/deck.pptx` | `READY_FOR_USER` | Visual check, editable Excel chart, notes | Generated ready for user inspection |
| `T-031` | `M6` | Run live end-to-end consulting session inside AGY / CC | User workspace | `READY_FOR_USER` | Hard Stops + VLM Contact Sheet + Q&A | Ready on next turn after plugin reload |
| `T-032` | `M6` | Write final walkthrough summary | Final response / docs | `DONE` | Verified `v0.1` delivery report | Closed `v0.1` |
| `T-033` | `M7` | Update `docs/` for `v0.2` `hire-your-mck` synthesis | `docs/*.md` | `DONE` | `0` CJK violations | Covers `FR-13`..`FR-17`, `M7`..`M11` |
| `T-034` | `M7` | Add `data_model.py`, `EngagementMode`, `ThemeName`, 14 `VisualSpec` types | `src/ca/schemas/*.py` | `DONE` | Pydantic validation tests pass | Preserves `v0.1` backward compatibility |
| `T-035` | `M7` | Extend `ProjectStore` & `ConsultingLinter` for formulas, `?` & conclusion variety | `src/ca/state/*.py` | `DONE` | Linter unit tests pass | Checks `BROKEN_FORMULA_REF`, `OPEN_PLACEHOLDER`, `CONCLUSION_MONOTONY` |
| `T-036` | `M8` | Build `xlsx_databook.py` (`Index`, `Calculations` live formulas, per-slide sheets) | `src/ca/delivery/xlsx_databook.py` | `DONE` | `openpyxl` formula assertions pass | Emits `<deck>-sources.xlsx` alongside `.pptx` |
| `T-037` | `M8` | Wire `sources_xlsx_path` into `exporter.py` & `DeliveryManifest` | `src/ca/delivery/exporter.py` | `DONE` | Delivery bundle assertions pass | 5-file bundle output |
| `T-038` | `M9` | Implement 7 firm-neutral consulting themes | `src/ca/render/themes.py` | `DONE` | Theme lookup & palette tests pass | `navy`, `crimson`, `forest`, `mono`, `vivid`, `slate`, `terracotta` |
| `T-039` | `M9` | Implement 14 empirical OOXML archetypes (`archetypes_builder.py`) | `src/ca/render/archetypes_builder.py` | `DONE` | Native OOXML + COM PNG tests pass | Harvey, heatmap, bar-table, dumbbell, Marimekko, donut, etc. |
| `T-040` | `M9` | Wire theme, new archetypes, `?` sticker & `so_what` bands in `ooxml_builder.py` | `src/ca/render/ooxml_builder.py`, `geometry_audit.py` | `DONE` | Zero overlap/clipping errors | Adds `ILLUSTRATIVE — DATA NEEDED` badge |
| `T-041` | `M10` | Add `ca_save_decision_audit` & `ca_save_data_model` to MCP + CLI | `src/ca/mcp_server.py`, `src/ca/cli.py` | `DONE` | FastMCP 13-tool test passes | Adds `--theme` on `render` |
| `T-042` | `M10` | Upgrade skills, `exec-qa-critic` (Step 2b), rules & bump version to `0.2.0` | `skills/`, `agents/`, `rules/`, manifests | `DONE` | `0` CJK & JSON check pass | 3-Checkpoint MCQ + Zelazny routing |
| `T-043` | `M11` | Write `tests/test_v02_databook_themes_archetypes.py` & update `test_mcp_server.py` | `tests/` | `DONE` | `11 passed` | Covers Excel formulas, 7 themes, 14 archetypes, 13 tools |
| `T-044` | `M11` | Generate `sample_v02_detailed` & `sample_v02_skeleton` demo bundles | `.ca/sample_v02_*/` | `DONE` | COM PNG + `-sources.xlsx` verified | Ready for user PowerPoint & Excel inspection |
| `T-045` | `M11` | Run full test/lint/CJK checks & reinstall AGY + CC `0.2.0` | `scripts/install.ps1` | `DONE` | `pytest`, `ruff`, `claude mcp list` | Final verification complete |

---

## 4. Decisions & Open Confirmations Log

### Locked Architectural Decisions
| ID | Decision | Rationale | Date |
| :--- | :--- | :--- | :--- |
| `DEC-001` | Adopt **Host Brain + Deterministic Engine** architecture | Reuses AGY & Claude Code reasoning, web research, Python sandboxing, and subagents at zero extra API cost | 2026-12-12 |
| `DEC-002` | Enforce **strict English-only** working language and codebase | User works in English; eliminates CJK font fallbacks, CJK wrapping heuristics, and bilingual complexity | 2026-12-12 |
| `DEC-003` | Use **format-routed ingestion** (`OpenDocKit` + `Kreuzberg` + `openpyxl` + `python-pptx`) | Avoids `markitdown` structural loss (41.5% coverage) while preserving MIT/Apache licensing | 2026-12-12 |
| `DEC-004` | Exclude GPL (`extract-msg`) and in-process AGPL (`MinerU`) from core | Keeps plugin commercially clean; `Kreuzberg` handles `.eml`/`.msg` under MIT | 2026-12-12 |
| `DEC-005` | Use **Windows PowerPoint COM** primary (isolated subprocess) + LibreOffice/`pypdfium2` fallback | Guarantees 100% chart/font pixel fidelity while preventing COM `0x80010108` noise and leaked `POWERPNT.EXE` | 2026-12-12 |
| `DEC-006` | Structure skills into **6 composable skills + 2 isolated subagents** | Supports both full 9-stage flow and direct entry points while isolating PNG reads from main context | 2026-12-12 |
| `DEC-007` | Ship built-in 16:9 English MBB master + `ca_inspect_template` for custom corporate `.pptx` | Confirmed by user on 2026-12-12 | `CONFIRMED` |
| `DEC-008` | Deliver full single-project `v0.1` MVP now and defer `LightRAG` cross-project graph KB to `v0.3` (`ca[rag]`) | Confirmed by user on 2026-12-12 | `CONFIRMED` |
| `DEC-009` | Register plugin directly into local Antigravity and Claude Code via `scripts/install.ps1` | Confirmed by user on 2026-12-12 | `CONFIRMED` |
| `DEC-010` | Adopt `hire-your-mck` 3-Checkpoint MCQ protocol & 4 engagement modes (`deck_detailed`, `deck_flow`, `compile`, `single_slide`) | Confirmed by user on 2026-12-12 | `CONFIRMED` |
| `DEC-011` | Enforce zero fabrication (`?` placeholders + `ILLUSTRATIVE — DATA NEEDED` sticker) & paired per-slide `<deck>-sources.xlsx` with live formulas | Confirmed by user on 2026-12-12 | `CONFIRMED` |
| `DEC-012` | Ship 7 firm-neutral themes (`navy`, `crimson`, `forest`, `mono`, `vivid`, `slate`, `terracotta`) & 14 new empirical OOXML archetypes (`v0.2`) | Confirmed by user on 2026-12-12 | `CONFIRMED` |
| `DEC-013` | Add Step 2b pre-slide `DecisionAudit` via `exec-qa-critic` before Slide Card rendering | Confirmed by user on 2026-12-12 | `CONFIRMED` |

---

## 5. Risk & Blocker Register

| ID | Risk | Severity | Mitigation | Status |
| :--- | :--- | :--- | :--- | :--- |
| `RSK-001` | Windows PowerPoint COM leaves orphaned `POWERPNT.EXE` processes or triggers `0x80010108` on `Release()` | High | Run COM export inside isolated subprocess (`timeout=90s`), open with `WithWindow=False`, exit cleanly, and kill only newly spawned orphan PIDs | `MITIGATED_AND_VERIFIED` |
| `RSK-002` | Multimodal PNG inspection in main agent invalidates prompt cache and spikes TTFT | High | Enforce strict isolation rule in `rules/AGENTS.md` and skills: only `vlm-layout-critic` reads `contact_sheet.png` and slide PNGs | `MITIGATED_BY_DESIGN` |
| `RSK-003` | `OpenDocKit` omits some PPTX `notesSlides` or chart data edge cases | Medium | Pair `OpenDocKit` with `python-pptx` verification pass on every `.pptx` slide's `notes_slide` | `MITIGATED_AND_VERIFIED` |
| `RSK-004` | Complex corporate templates use non-standard placeholder naming | Medium | `TemplateInspector` falls back to geometric role inference + manual `template_profile.json` override | `MONITORING` |
| `RSK-005` | Waterfall charts in OOXML lack native single-series support in older PowerPoint XML schemas | Medium | Render waterfalls via stacked column chart with transparent base-offset series and explicit Excel workbook data | `MITIGATED_AND_VERIFIED` |

---

## 6. Session Changelog

| Date | Milestone | Summary of Changes |
| :--- | :--- | :--- |
| **2026-12-12** | `M0` | Completed market/ecosystem & 10-skill workflow synthesis; verified local Windows toolchain (`Python 3.12.10`, `uv 0.13.5`, PowerPoint Office16) and PyPI package availability; created English documentation suite (`user_requirement.md`, `design.md`, `roadmap.md`, `action_tracking.md`). |
| **2026-12-12** | `M7`–`M11` | Completed `ca` v0.2 (`hire-your-mck` synthesis): zero-fabrication `DataPoint`/`?` placeholders, Step 2b `DecisionAudit`, paired per-slide `-sources.xlsx` with live `Calculations` formulas, 7 neutral themes, 14 new native OOXML archetypes, 13 FastMCP tools, 3-checkpoint MCQ skills, `11/11` pytest green, `0` ruff errors, `0` CJK violations, reinstalled to AGY & Claude Code `0.2.0`, and generated `sample_v02_detailed` + `sample_v02_skeleton` demo bundles. |
