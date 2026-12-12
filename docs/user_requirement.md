# Consultant Agent (`ca`) — User & Functional Requirements

> **Document Status**: Baseline v0.2 | **Last Updated**: 2026-12-12 | **Working Language**: English-Only

---

## 1. Executive Summary & Vision

**Consultant Agent (`ca`)** is an English-only, consultant-grade presentation creation, visual quality assurance, and executive rehearsal plugin built to run natively inside **Antigravity (AGY)** and **Claude Code (CC)**.

### Problem Statement
Market and open-source ecosystem research highlights a clear gap in AI presentation tooling:
1. **Top-tier consulting platforms are closed assets**: Leading firms (BCG GENE/Deckster, McKinsey Lilli, Deloitte PairD/Zora AI, EY.ai, Accenture AI Refinery) operate closed, proprietary multi-agent systems backed by internal knowledge bases, while recent security incidents (such as the 2026 Lilli exposure) underscore the importance of strict local governance and document-level access boundaries.
2. **Commercial SaaS tools prioritize layout over analysis**: Tools such as Gamma, Microsoft Copilot, Google Gemini in Slides, Plus AI, Beautiful.ai, and general web agents (Manus/Genspark) struggle when given sparse prompts mixed with heterogeneous enterprise files. They frequently suffer from weak MECE problem decomposition, cross-document hallucinations, degraded static-image charts upon `.pptx` export, and inability to strictly honor corporate Slide Masters.
3. **Computer-use agents remain unreliable**: Independent benchmarks show top computer-use agents achieving roughly ~45% completion on real PowerPoint tasks (compared to ~80% for humans).
4. **Open-source ecosystems are fragmented across four disconnected layers**: Native OOXML rendering (`ppt-master`, `PPTAgent`), multi-source parsing (`OpenDocKit`, `Kreuzberg`, `Docling`), dynamic graph RAG (`LightRAG`, `RAGFlow`), and long-horizon orchestration (`DeerFlow 2.0`, `GPT Researcher`) exist separately, without an integrated consulting state machine, structured planning schema, VLM visual QA loop, and co-source speaker-note workflow.

### Product Strategy: "Host Brain + Deterministic Engine"
Rather than rebuilding a standalone web app, LLM router, or multi-agent runtime, `ca` turns **Antigravity** and **Claude Code** into the consulting brain and orchestrator, while encapsulating the missing deterministic engineering barriers inside a local Python Core + stdio MCP Server (`consultant_agent`) + CLI (`ca`).

---

## 2. Target Users, Host Environments & Working Language

### Target Personas
- **Management & Strategy Consultants**: Rapidly synthesize messy client materials into MECE, hypothesis-driven decks with full numerical provenance and executive Q&A prep.
- **Product Managers & Founders**: Build persuasive pitch decks, QBRs, PRDs-to-decks, and roadmap reviews grounded in spreadsheets, emails, and markdown specs.
- **Trainers, Educators & Knowledge Creators**: Convert structured Markdown notes, courseware, and reference materials into clean visual decks with timed speaker scripts.
- **Academic Researchers**: Transform papers, experimental tables, and research notes into structured defense or seminar presentations passing the Ghost Deck Test.

### Host Environments
- **Antigravity (AGY)**: Installed as a global/workspace plugin (`consultant-agent`) with `plugin.json`, `mcp_config.json`, `rules/AGENTS.md`, `skills/`, and `agents/`.
- **Claude Code (CC)**: Installed as a dual-compatible plugin (`.claude-plugin/plugin.json`, `.mcp.json`, `commands/`, `skills/`, `agents/`).
- **Local-First Single-Tenant Workspace**: All project artifacts, parsed evidence, state checkpoints, rendered previews, and deliverables reside under `<workspace>/.ca/<project_id>/`, with ACL metadata hooks preserved for future enterprise multi-user expansion.

### Working Language Invariant
- **Strict English-Only**: All generated slides, Action Titles, charts, footnotes, speaker scripts, Q&A guides, prompts, schemas, Linter rules, and repository documentation operate strictly in **English**.
- No Chinese/CJK-specific typography fallbacks, CJK line-wrapping heuristics, CJK OCR pipelines, or bilingual formatting branches will be included.

---

## 3. The 9-Stage Creation Pipeline

`ca` standardizes presentation creation around a disciplined 9-stage workflow while allowing users to enter directly at any stage (e.g., outline-only, Markdown-to-slides, speaker-notes-only, or deck review/polish):

```text
Materials -> Structure -> Storyline -> Slides -> Charts -> Visuals -> Speaker Notes -> Export -> Review
```

| Stage | Core Purpose |
| :--- | :--- |
| **1. Materials** | Deterministic format-routed ingestion of heterogeneous inputs into cited `EV-xxx` evidence items. |
| **2. Structure** | Hard Stop 1 requirement scoping, scenario playbook selection, and high-level narrative skeleton. |
| **3. Storyline** | Minto Pyramid Governing Thought, SCQA arc, MECE hypothesis tree, and Ghost Deck Test approval (Hard Stop 2). |
| **4. Slides** | 8-field Slide Cards separating screen-dense visual synthesis from spoken elaboration. |
| **5. Charts** | Native editable OOXML `c:chart` objects backed by embedded Excel workbooks and styled native tables. |
| **6. Visuals** | Corporate Slide Master alignment and rich visual primitives (matrices, chevrons, timelines, KPI grids, callouts). |
| **7. Speaker Notes** | Co-source heterogeneous speaker tracks with transitions, `Placement Rationales`, and 130-150 WPM pacing. |
| **8. Export** | Delivery package assembly: PEI L3 `.pptx`, `speaker_script.md`, `executive_qa.md`, and `traceability_matrix.md`. |
| **9. Review** | OOXML integrity check, geometry audit, rendered PNG Contact Sheet + VLM critic patching, and executive Q&A stress test. |

---

## 4. Functional Requirements

### `FR-01`: Dual-Host Integration (AGY & Claude Code)
- Package `ca` as a unified plugin (`consultant-agent`) consumable by both Antigravity and Claude Code.
- Expose a stdio FastMCP server (`consultant_agent`, invoked via `ca mcp`) providing 11 `ca_*` tools alongside a 1:1 equivalent CLI (`ca ...`).
- Provide 6 composable skills (`ca-deck-orchestrator`, `ca-storyline`, `ca-md-to-slides`, `ca-visual-design`, `ca-speaker-notes`, `ca-deck-polisher`) and 2 isolated critic subagents (`vlm-layout-critic`, `exec-qa-critic`).
- Provide PowerShell install/uninstall scripts (`scripts/install.ps1`, `scripts/uninstall.ps1`) targeting `~/.gemini/config/plugins/consultant-agent/` and `~/.claude/`.

### `FR-02`: Format-Routed Multi-Source Ingestion
- Never rely solely on a single generic converter such as `markitdown` (which drops annotations, speaker notes, and emits raw MIME for emails).
- Route ingestion deterministically by file extension across 7 heterogeneous input classes:
  1. **Sparse User Hints**: Triage missing audience, decision ask, duration, and scope for Hard Stop 1 clarification.
  2. **`.pptx` / `.ppt` Decks**: Extract slide text, native chart data tables, SmartArt nested lists, merged cells via `OpenDocKit`, and verify 100% `notesSlides` extraction via `python-pptx`.
  3. **`.eml` / `.msg` & `.zip` / `.7z` Archives**: Extract headers (sender, recipients, timestamp, subject), compressed RTF bodies, reply threads, and recursive attachments via `Kreuzberg`.
  4. **`.docx` / `.pdf` Documents**: Extract merged tables, comments/revisions context, and formulas via `OpenDocKit` (upgrading to optional `ca[docling]` when installed for heavy multi-column/scanned PDFs); extract high-resolution embedded figures to `evidence/assets/`.
  5. **`.xlsx` / `.csv` Spreadsheets**: Preserve multi-sheet structure, headers, and exact numeric values via `openpyxl` / `csv`.
  6. **`.md` / `.txt` Notes**: Parse via H1/H2/H3 parent-child chunking to preserve section context.
  7. **Enterprise Knowledge Folders**: Index multi-file directories into a unified evidence store with local BM25 + metadata search and `acl_tags` fields.
- Assign every extracted chunk, table, email, or slide note a deterministic provenance ID (`EV-001`, `EV-002`, ...) storing source path, file type, location (page/slide/sheet/email timestamp), and content.

### `FR-03`: Dual Hard-Stop Consulting Workflow
- Enforce a mandatory two-gate human-in-the-loop workflow for full deck creation:
  - **Silent Pre-Research**: Ingest local materials, inspect template, identify context gaps before bothering the user.
  - **Hard Stop 1 (Structured Requirement Interview)**: Present 3-5 targeted decision questions with recommended defaults (audience persona, granularity, decision ask, duration/slide budget, scenario playbook, template). Execution must pause and lock `02_brief.json` only after explicit user confirmation.
  - **Deep Research & Synthesis**: Query local `EV-xxx` evidence and use host web/Python tools to fill numerical or market gaps.
  - **Hard Stop 2 (Storyline & Action Title Approval)**: Present the Governing Thought, narrative skeleton, MECE hypothesis tree with economic drivers, and slide-by-slide Action Titles. Execution must pause and lock `03_storyline.json` only after explicit user confirmation.
- Mechanically block `ca_render_deck` in Python code if either `brief` or `storyline` gate approval is missing.

### `FR-04`: Multi-Scenario Narrative Playbooks & Ghost Deck Test
- Support four structured narrative playbooks sharing the same typed state machine:
  - `consulting`: Minto Pyramid Governing Thought + SCQA + MECE hypothesis tree with economic drivers (price/volume/cost/cash flow levers), required evidence, and decision impact.
  - `pitch`: `Background -> Problem -> Insight -> Solution -> Evidence -> Action`.
  - `course`: Learning tension -> mental model / framework -> worked examples -> actionable checklist.
  - `academic`: Research gap -> core contribution -> methodology & experimental evidence -> limitations & future work, with standard citation formatting.
- Enforce the **Ghost Deck Test**: Extracting all `action_title` values sequentially without body content must read as a coherent, self-contained executive argument.

### `FR-05`: Deterministic English Consulting Linter
- Validate structured plans deterministically before rendering:
  - **Action Title Discipline**: Reject generic noun-label titles (e.g., `Overview`, `Background`, `Market Analysis`, `Current State`, `Summary`, `Agenda`, `Next Steps`, `Introduction`) on substantive content slides; enforce concise, insight-driven assertion sentences (target 8-18 words, `<=2` lines) containing an active verb and quantified insight where applicable.
  - **Numerical Grounding**: Scan numeric figures, percentages, and currency values in Slide Cards; flag any figure lacking an `EV-xxx` reference or explicit `modeled_assumption` tag as `UNVERIFIED_NUMBER`.
  - **Density & Rhythm**: Check per-slide word budgets, prevent `>2` consecutive slides with identical `layout_type`, and verify total speaker script time matches target duration.

### `FR-06`: Markdown-to-Slides Fast Lane
- Provide `ca-md-to-slides` to convert structured Markdown documents, lecture notes, or memos directly into Slide Cards and native `.pptx` files while preserving hierarchy, code/tables, and narrative pacing.

### `FR-07`: Corporate Template Preservation & Built-in English MBB Master
- **Template Inspector (`ca_inspect_template`)**: Parse any user-supplied corporate `.pptx` to extract `slideMaster`, `slideLayout` names, theme color palette, Latin font pairings, and semantic placeholder coordinates (`title`, `body`, `chart`, `table`, `footer`, `slide_number`) into `template_profile.json`.
- **Built-in 16:9 English MBB Master**: Ship a default 16:9 consulting Slide Master featuring clean Latin typography (`Segoe UI` / `Arial`), executive palette (`#0B2545` deep navy, `#334155` slate body, `#0284C7` accent blue, `#F1F5F9` soft card fill), uppercase category kicker zone, 2-line Action Title zone, standardized `Source:` footnote bar, and 10 semantic layouts.

### `FR-08`: PEI L3 100% Native Editable OOXML Rendering
- Generate 100% editable native PowerPoint objects (PEI Level 3) — never flat slide screenshots:
  - **Native `c:chart` Objects**: Backed by real embedded Excel worksheets (bar, clustered/stacked column, line, dual-axis combo, scatter/bubble, and consulting waterfall/bridge charts).
  - **Styled Native Tables**: Header fill, zebra striping, right-aligned numeric columns, and total/highlight row styling.
  - **Visual Slide Primitives**: Cover, executive summary, section divider/agenda tracker, big-stat/quote insight callout, horizontal/chevron process flow, two-column comparison, 2x2 strategic matrix, pyramid/methodology framework, KPI dashboard grid, and action/roadmap summary.
  - **Controlled SVG-to-OOXML Vector Mapping**: Convert constrained geometric vector diagrams into native editable PowerPoint shapes with adjustment handles where needed.
  - **Automatic Provenance Footers**: Render `Source: EV-xxx (<file>, <location>)` footnotes at the bottom of every content slide.
  - **Semantic Element Tagging**: Stamp every rendered shape, chart, and table with a stable `ca_id` (e.g., `s03.title`, `s03.chart.0`) inside `<p:cNvPr descr="ca_id=...">`.

### `FR-09`: Atomic Element-Level Editing
- Provide `ca_patch_slide` (JSON Patch targeted by `slide_id` and `ca_id`) supporting `set_text`, `set_font_size`, `move_resize`, `set_color`, `update_table_cell`, `update_chart_series`, `update_notes`, `delete_element`, and `rerender_slide`.
- Create an automatic backup snapshot before patching and re-run OOXML integrity + geometry checks afterward so fixing one metric never breaks surrounding slide geometry.

### `FR-10`: Co-Source Heterogeneous Speaker Notes & Time Calibration
- Split screen content from spoken delivery during Slide Card authoring (never wait until after rendering to "describe the slide"):
  - Screen retains dense Action Title, synthesized bullets, and charts/tables.
  - `SpeakerTrack` captures `opening_hook`, `transition_from_prev`, `placement_rationales` (explicitly explaining why a chart/formula is shown and how to guide the audience's eye), `verbal_elaboration`, `timing_sec`, and `anticipated_questions`.
- Calibrate pacing using standard English executive delivery speed (**130-150 WPM**).
- Write formatted notes directly into native PPTX `notesSlides` and export `speaker_script.md`.
- Support standalone `ca-speaker-notes` execution on existing external `.pptx` files.

### `FR-11`: Dual-Layer Visual QA & Standalone Deck Polisher
- **OOXML Package Validation (`validate_ooxml_package`)**: Verify ZIP structure, `.rels` targets, slide references, and chart XML consistency after every render or patch.
- **Layer 1 Deterministic Geometry Audit (`geometry_audit`)**: Inspect EMU coordinates to detect unintended element overlaps, canvas clipping/margin violations, Pillow-based Latin word-wrap text overflow, missing Action Titles, and missing `Source:` footers.
- **Layer 2 High-Resolution Preview & Contact Sheet**:
  - Render 1920x1080 per-slide PNGs via Windows native **PowerPoint COM (`comtypes`)** with strict timeouts and guaranteed process cleanup; fall back to Headless **LibreOffice + `pypdfium2`** when PowerPoint is unavailable.
  - Assemble a `3xN` panoramic `contact_sheet.png` for rapid deck-wide visual coherence review.
- **Isolated `vlm-layout-critic` Subagent**: Inspects `contact_sheet.png` and flagged slide PNGs outside the main context window, enforcing a `>=7.0 / 10` quality gate and returning compact text-only `ca_patch_slide` instructions (up to 2 repair rounds).
- **Standalone Polisher (`ca-deck-polisher`)**: Accept arbitrary external `.pptx` files and perform a 4-dimension review covering narrative logic flow, Action Title strength, slide crowding/overflow, and visual/template consistency.

### `FR-12`: Executive Q&A Stress Test & Audit Traceability Pack
- **Isolated `exec-qa-critic` Subagent**: Reviews the finished deck against raw `evidence/` from a skeptical Board / CFO / Procurement perspective to uncover logic leaps, unstated assumptions, and cross-document metric discrepancies.
- **Delivery Bundle (`ca_export_delivery`)**: Export:
  1. `<deck_name>.pptx` (PEI L3 editable with `notesSlides`)
  2. `<deck_name>-sources.xlsx` (paired per-slide Excel audit workbook with live `Calculations` formulas)
  3. `speaker_script.md` (timed talk track with transitions & `Placement Rationales`)
  4. `executive_qa.md` (slide-linked tough questions, risk flags, and evidence-backed responses)
  5. `traceability_matrix.md` (audit table mapping each slide's Action Title and metrics to `EV-xxx` source files and exact page/slide/sheet locations)

### `FR-13`: 3-Checkpoint MCQ Protocol & 4 Engagement Modes (`v0.2`)
- Support four structured engagement modes: `deck_detailed` (full sourced deck), `deck_flow` (skeleton ghost deck with explicit `?` data-needed slots), `compile` (re-layout an existing finished analysis or deck without altering meaning), and `single_slide`.
- Structure user alignment around **three fast multiple-choice checkpoints** (each option set puts the recommended path first):
  - **Checkpoint 1 (Brief MCQ)**: Engagement mode, material source, audience & decision ask, and visual theme selection.
  - **Checkpoint 2 (Storyline MCQ)**: Approve Governing Thought, Executive Summary, Ghost Deck Action Titles, and Zelazny-routed archetypes **before** heavy data collection.
  - **Checkpoint 3 (Missing Data MCQ)**: Triggered only when `?` placeholders remain in `deck_detailed`, offering explicit resolution paths per gap (sourced benchmark estimate, upload/paste data, wider search, or keep `?`).

### `FR-14`: Zero-Fabrication `DataPoint`, `?` Placeholders & `ILLUSTRATIVE — DATA NEEDED` Sticker (`v0.2`)
- Never invent or round illustrative numbers. Every quantitative metric is modeled as a typed `DataPoint` with `source_tier` (`T1`–`T4`), `url`, verbatim `excerpt`, `locator`, `accessed` date, and optional `derived_from` + `CalcSpec` formula.
- Unresolved figures become explicit `placeholder=True` (`"?"`) entries paired with `DataRequirement` records listing candidate sources; any slide containing `"?"` automatically displays an amber `ILLUSTRATIVE — DATA NEEDED` corner sticker.

### `FR-15`: Paired Per-Slide Excel Source Workbook (`<deck>-sources.xlsx`) (`v0.2`)
- Emit a companion `<deck>-sources.xlsx` workbook alongside every exported `.pptx` containing:
  1. `Index` sheet summarizing page status, sourced counts, missing `?` counts (`=SUM(...)` totals), and clickable sheet links.
  2. `Calculations` sheet compiling derived `CalcSpec` metrics (`sum`, `diff`, `mul`, `div`, `ratio`, `pct_change`, `cagr`, `custom_excel`) into **live recalculating Excel formulas**.
  3. One dedicated sheet per content slide (`p2 (s02)`, `p3 (s03)`, ...) listing every metric's value, unit, period, source tier/grade (`A`/`B`/`C`/`E`), clickable URL, verbatim excerpt, calculation link, and amber-highlighted `MISSING (?)` rows.

### `FR-16`: 7 Neutral Consulting Themes, 26+ Empirical Archetypes & Zelazny Routing (`v0.2`)
- Ship **7 firm-neutral executive themes** (`navy`, `crimson`, `forest`, `mono`, `vivid`, `slate`, `terracotta`) while retaining custom corporate `.pptx` Slide Master support.
- Expand native editable OOXML exhibit primitives to **26+ archetypes** (adding `harvey_ball_table`, `heatmap`, `bar_table`, `dumbbell`, `marimekko`, `donut_grid`, `from_to`, `issue_tree`, `calculation_bridge`, `estimate_model`, `numbered_levers`, `case_example`, `timeline_roadmap`, and `initiative_one_pager`), guided by Zelazny's comparison-to-archetype routing table and conclusion-device variety rules.

### `FR-17`: Step 2b Pre-Slide `DecisionAudit` (`v0.2`)
- Prior to Slide Card rendering in `deck_detailed` mode, run an adversarial pre-slide audit (`DecisionAudit`) documenting constraints & known costs, the strongest skeptical alternative, failure threshold sensitivity, base vs. stress case outcomes, gap-closing options, and 2–5 quantitative decision gates.

---

## 5. Non-Functional Requirements

- **`NFR-01` English-Only Invariant**: All codebase artifacts, schemas, skills, prompts, templates, and deliverables must be 100% English with zero CJK special-casing.
- **`NFR-02` Zero Extra API Keys in v0.1**: All reasoning, web search, VLM layout review, and Q&A red-teaming execute through the host (AGY or Claude Code) and its subagent system.
- **`NFR-03` License Hygiene**: Core runtime dependencies must use permissive licenses (MIT / Apache-2.0 / BSD). Exclude GPL (`extract-msg`) and in-process AGPL (`MinerU`).
- **`NFR-04` Prompt Cache & Context Hygiene**: Slide PNGs and `contact_sheet.png` must only be read inside the isolated `vlm-layout-critic` subagent, never loaded into the main conversation turn.
- **`NFR-05` Deterministic Resumability**: Every workflow phase persists human-readable JSON state under `.ca/<project_id>/`, allowing work to pause at Hard Stops and resume cleanly across sessions.
- **`NFR-06` Native Windows Fidelity with Cross-Platform Fallback**: Prioritize native Microsoft PowerPoint COM export on Windows for 100% font/chart parity while preserving headless LibreOffice + `pypdfium2` support.

---

## 6. Explicit Out-of-Scope (v0.1)

The following items are intentionally excluded from v0.1 to keep the core engine sharp and fast:
- Standalone web SaaS UI (FastAPI + React/Next.js frontend) or hosted cloud deployment.
- Multi-tenant authentication server or database-backed user management.
- Chinese/CJK font fallback stacks, vertical text, CJK word-segmentation wrapping, or CJK OCR tuning.
- Image-only / HTML-screenshot-only presentation generation (L0/L1 rasterized slides).
- In-process AGPL `MinerU` bundling (reserved only as an optional isolated microservice boundary in future releases).
