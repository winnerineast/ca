# Consultant Agent (`ca`) — Technical Architecture & System Design

> **Document Status**: Baseline v0.2 | **Last Updated**: 2026-12-12 | **Target Runtime**: Python `>=3.12` (`uv`), AGY & Claude Code

---

## 1. Architecture Overview: "Host Brain + Deterministic Engine"

Instead of duplicating an autonomous runtime (e.g., LangGraph + DeerFlow + FastAPI + separate LLM/VLM API keys), **Consultant Agent (`ca`)** splits responsibilities cleanly between the **Host Agent** (Antigravity or Claude Code) and a **Deterministic Local Python Engine** communicated with over stdio MCP (`consultant_agent`) or CLI (`ca`).

```mermaid
flowchart TB
    User["User (Sparse Hints + Mixed Files / Corporate Template)"] --> Host

    subgraph Host["Host Agent Layer (Antigravity / Claude Code)"]
        Skills["6 Composable Skills\n(ca-deck-orchestrator, ca-storyline, ca-md-to-slides,\nca-visual-design, ca-speaker-notes, ca-deck-polisher)"]
        MainAgent["Host Brain\nReasoning / Web Research / Python Modeling / Hard-Stop Interviews"]
        VLMSub["Isolated Subagent: vlm-layout-critic\nReads contact_sheet.png + slide PNGs -> Text-only Patch JSON"]
        QASub["Isolated Subagent: exec-qa-critic\nBoard/CFO Red-Team Audit vs. Raw Evidence"]
    end

    Host <-->|"stdio FastMCP (ca mcp) / CLI"| Engine

    subgraph Engine["ca Deterministic Engine (Python 3.12 + uv)"]
        direction TB
        Ingest["1. Format-Routed Ingestion & Evidence Store\nOpenDocKit + Kreuzberg + openpyxl + Markdown\n-> .ca/<id>/evidence/ (EV-xxx)"]
        State["2. Consulting State Machine & Linter\nTyped Schemas (Brief / Storyline / SlideCard)\nHard-Stop Gate Enforcement + English Linter"]
        Render["3. Template Inspector, Native OOXML & Patcher\nMBB Master + Corporate Inspector + python-pptx\nc:chart (Excel) + Diagrams + SVG->OOXML + JSON Patch"]
        QA["4. Validation, Preview & Delivery Exporter\nOOXML Validator + Geometry Audit + PPT COM / LibreOffice\n-> .pptx + speaker_script.md + executive_qa.md + traceability_matrix.md"]
    end

    Ingest --> State --> Render --> QA
    QA -->|"PNG paths"| VLMSub
    VLMSub -->|"ca_patch_slide"| Render
    QA -->|"deck + EV-xxx"| QASub
```

### Architectural Rationale
1. **Zero redundant orchestration/API cost**: AGY and Claude Code already supply frontier reasoning, web search, Python sandboxing, interactive human-in-the-loop pauses, and subagent isolation.
2. **Hard engineering barriers stay deterministic**: Schema validation, `notesSlides` preservation, PEI L3 OOXML chart/table serialization, coordinate overlap auditing, and atomic element patching are 100% deterministic in Python.
3. **Verified local toolchain compatibility**: Confirmed on Windows 11 with `Python 3.12.10`, `uv 0.13.5`, Microsoft PowerPoint (`Office16\POWERPNT.EXE`), and PyPI availability of all core permissive-licensed libraries (`fastmcp 4.2.9`, `pydantic 2.14.4`, `python-pptx 1.0.2`, `opendockit 0.4.2`, `kreuzberg 4.10.4` with `win_amd64` wheel, `openpyxl 3.1.5`, `lxml 6.2.1`, `Pillow 13.0.0`, `svgpathtools 1.8.0`, `pypdfium2 5.15.2`, `comtypes 1.5.0`).

---

## 2. Repository Layout & Dual-Host Plugin Packaging

A single repository at `c:\Users\lilin\ca\` houses the Python engine, shared skills, critic subagents, and manifests for both Antigravity and Claude Code:

```text
c:\Users\lilin\ca\
├── pyproject.toml                       # uv project; entry point `ca = "ca.cli:app"`
├── README.md                            # Repository overview
├── LICENSE                              # Project license
├── docs/
│   ├── user_requirement.md              # Functional & non-functional requirements
│   ├── design.md                        # System architecture & technical specs
│   ├── roadmap.md                       # Phased milestones & roadmap
│   └── action_tracking.md               # Live progress, backlog, decisions & risks
├── plugin.json                          # Antigravity plugin manifest (`consultant-agent`)
├── mcp_config.json                      # Antigravity MCP registration (`consultant_agent`)
├── rules/
│   └── AGENTS.md                        # AGY always-on routing & image-isolation rules
├── .claude-plugin/
│   └── plugin.json                      # Claude Code plugin manifest (`consultant-agent`)
├── .mcp.json                            # Claude Code MCP registration (`consultant_agent`)
├── commands/
│   ├── deck.md                          # /ca:deck   (full 9-stage orchestration)
│   ├── patch.md                         # /ca:patch  (atomic slide editing)
│   └── review.md                        # /ca:review (4-dimension polish + Q&A audit)
├── skills/
│   ├── ca-deck-orchestrator/SKILL.md    # End-to-end 9-stage consulting SOP
│   ├── ca-storyline/SKILL.md            # Outline & storyline builder + Ghost Deck Test
│   ├── ca-md-to-slides/SKILL.md         # Markdown / notes fast-lane converter
│   ├── ca-visual-design/SKILL.md        # Corporate template, visual primitives & charts
│   ├── ca-speaker-notes/SKILL.md        # Co-source speaker script & WPM time calibration
│   └── ca-deck-polisher/SKILL.md        # 4-dimension review, Contact Sheet & Q&A polish
├── agents/
│   ├── vlm-layout-critic.md             # Isolated multimodal visual QA subagent
│   └── exec-qa-critic.md                # Isolated executive red-team Q&A subagent
├── scripts/
│   ├── install.ps1                      # uv sync + master build + AGY/CC installation
│   └── uninstall.ps1                    # Clean removal from AGY/CC plugin directories
├── src/ca/
│   ├── __init__.py
│   ├── cli.py                           # Typer CLI (`ca mcp` + 1:1 tool subcommands)
│   ├── mcp_server.py                    # FastMCP stdio server exposing 11 `ca_*` tools
│   ├── schemas/
│   │   ├── project.py                   # ProjectState, GateApproval, IntakeSummary, RequirementBrief
│   │   ├── storyline.py                 # StorylineOutline, SCQAStructure, MECEBranch, SlideOutlineStub
│   │   ├── slide_card.py                # SlideCard, SpeakerTrack, strongly-typed VisualSpec unions
│   │   └── qa.py                        # LintIssue, AuditIssue, SlidePatch, DeliveryManifest
│   ├── state/
│   │   ├── store.py                     # `.ca/<project_id>/` persistence & hard-gate guardrails
│   │   └── linter.py                    # English Action Title, Ghost Deck, grounding & density checks
│   ├── ingest/
│   │   ├── router.py                    # Deterministic extension-based routing dispatcher
│   │   ├── evidence_store.py            # `EV-xxx` store, BM25 search, EvidenceIndex interface
│   │   └── extractors/
│   │       ├── pptx_extractor.py        # OpenDocKit + python-pptx notesSlides verification
│   │       ├── email_archive_extractor.py # Kreuzberg (.eml/.msg/.zip/.7z)
│   │       ├── document_extractor.py    # OpenDocKit + optional ca[docling] (.docx/.pdf)
│   │       ├── tabular_extractor.py     # openpyxl / csv exact structured tables
│   │       └── markdown_extractor.py    # H1/H2/H3 parent-child chunker
│   ├── templates/
│   │   ├── mbb_default.pptx             # Generated 16:9 English MBB master deck
│   │   └── build_mbb_master.py          # Deterministic master deck generator
│   ├── render/
│   │   ├── template_inspector.py        # SlideMaster / SlideLayout / placeholder parser
│   │   ├── ooxml_builder.py             # Core deck builder, `ca_id` tagging, footers & notesSlides
│   │   ├── chart_builder.py             # Native c:chart + embedded Excel (incl. waterfall bridge)
│   │   ├── table_builder.py             # Styled native OOXML tables
│   │   ├── diagram_builder.py           # 2x2 matrix, chevron flow, KPI grid, pyramid, timeline
│   │   ├── svg_to_ooxml.py              # Controlled SVG path -> native PowerPoint vector shapes
│   │   └── patcher.py                   # Atomic JSON Patch by `ca_id` with snapshot backup
│   ├── qa/
│   │   ├── ooxml_validator.py           # ZIP/XML/.rels/chart schema integrity validator
│   │   ├── geometry_audit.py            # Overlap, clipping, Latin font-metric overflow & footer checks
│   │   └── preview_renderer.py          # Win PowerPoint COM / LibreOffice + 3xN Contact Sheet
│   └── delivery/
│       └── exporter.py                  # speaker_script.md, executive_qa.md, traceability_matrix.md
└── tests/
    ├── test_ingest.py
    ├── test_state_and_linter.py
    ├── test_render_and_patch.py
    ├── test_qa_and_preview.py
    └── test_mcp_server.py
```

### Skill-to-Pipeline Mapping (6 Composable Skills)

| Plugin Skill | Trigger Scope | Covered Pipeline Stages | Primary MCP Tools Used |
| :--- | :--- | :--- | :--- |
| `ca-deck-orchestrator` | Full end-to-end deck from hints/mixed files | All 9 stages (`Materials -> Review`) | All 11 `ca_*` tools + both critic subagents |
| `ca-storyline` | Outline & narrative design before building slides | `Structure -> Storyline` | `ca_init_project`, `ca_ingest`, `ca_save_brief`, `ca_save_storyline` |
| `ca-md-to-slides` | Direct Markdown / course notes conversion | `Materials (MD) -> Slides -> Export` | `ca_ingest`, `ca_save_slide_cards`, `ca_render_deck` |
| `ca-visual-design` | Template mapping, visual layouts & chart slides | `Slides -> Charts -> Visuals` | `ca_inspect_template`, `ca_render_deck`, `ca_patch_slide` |
| `ca-speaker-notes` | Co-source talk track for new or existing `.pptx` | `Speaker Notes` | `ca_ingest`, `ca_patch_slide`, `ca_export_delivery` |
| `ca-deck-polisher` | 4-dimension audit & polish of any `.pptx` | `Review` | `ca_ingest`, `ca_audit_and_preview`, `ca_patch_slide`, `ca_export_delivery` |

---

## 3. Detailed Subsystem Designs

### 3.1 Ingestion & Evidence Store (`src/ca/ingest/`)

#### Deterministic Format Router
Incoming files or directories are routed strictly by extension (falling back cleanly without silent structure loss):

| Extension(s) | Extractor Module | Primary Engine | Preserved Structures |
| :--- | :--- | :--- | :--- |
| `.pptx`, `.ppt` | `pptx_extractor.py` | `OpenDocKit` + `python-pptx` | Slide text, native chart Excel tables, SmartArt nested lists, merged cells, and **100% verified `notesSlides`** |
| `.eml`, `.msg`, `.zip`, `.7z` | `email_archive_extractor.py` | `Kreuzberg` | Sender/recipient/date/subject headers, compressed RTF body, reply chains, recursive archive extraction |
| `.docx`, `.pdf` | `document_extractor.py` | `OpenDocKit` (optional `ca[docling]`) | Merged cells, comments/revisions context, LaTeX equations, extracted product images in `evidence/assets/` |
| `.xlsx`, `.csv` | `tabular_extractor.py` | `openpyxl` / `csv` | Multi-sheet boundaries, column headers, exact numeric values |
| `.md`, `.txt` | `markdown_extractor.py` | Native Python parser | H1/H2/H3 parent-child chunk hierarchy, fenced code/tables |

#### Evidence Item Schema & Index Abstraction
Every parsed unit is stored in `.ca/<project_id>/evidence/evidence.jsonl` as an `EvidenceItem`:
- `evidence_id`: `"EV-001"`, `"EV-002"`, ...
- `source_file`: original relative/absolute path
- `source_type`: `"pptx" | "email" | "docx" | "pdf" | "xlsx" | "csv" | "markdown" | "web_research"`
- `location`: structured locator (e.g., `"Slide 4 (Speaker Notes)"`, `"Page 12"`, `"Sheet 'P&L' Rows 3-18"`, `"Email 2026-10-14 Re: Q3 Pricing"`)
- `content`: clean English text / markdown table representation
- `structured_table`: optional 2D list for direct chart/table reuse
- `asset_paths`: extracted figure image paths
- `acl_tags`: list of access tags (default `["local_workspace"]`, reserved for enterprise ACL filtering)

Search is implemented behind an `EvidenceIndex` protocol (`search(query, top_k, filters)`) using pure-Python BM25 + metadata filtering in v0.1, allowing Phase 3 (`v0.3`) to plug in `LightRAG` incremental graph retrieval without altering MCP tools or state schemas.

---

### 3.2 Consulting State Machine, Typed Schemas & Linter (`src/ca/schemas/`, `src/ca/state/`)

#### Phase State Machine & Hard Gates
Project artifacts live in `.ca/<project_id>/`:

```mermaid
stateDiagram-v2
    [*] --> intake: "ca_init_project / ca_ingest"
    intake --> brief_locked: "ca_save_brief(approved_by_user=True) [Hard Stop 1]"
    brief_locked --> storyline_locked: "ca_save_storyline(approved_by_user=True) [Hard Stop 2]"
    storyline_locked --> cards_ready: "ca_save_slide_cards (Linter pass)"
    cards_ready --> rendered: "ca_render_deck (PEI L3 .pptx)"
    rendered --> qa_passed: "ca_audit_and_preview + vlm-layout-critic (>=7.0)"
    rendered --> rendered: "ca_patch_slide (atomic JSON Patch)"
    qa_passed --> delivered: "ca_export_delivery (4-file bundle)"
    delivered --> [*]
```

`ProjectStore` enforces gate invariants in code:
- `ca_save_storyline` requires `brief_locked` (unless explicitly overridden by a fast-lane mode such as `ca-md-to-slides` with recorded bypass flag).
- `ca_render_deck` in full consulting mode rejects calls if `brief` or `storyline` lack `approved_by_user=True`.

#### Core Pydantic Data Models
1. **`RequirementBrief` (`02_brief.json`)**:
   `topic`, `scenario_mode` (`"consulting" | "pitch" | "course" | "academic"`), `audience_persona`, `audience_granularity` (`"board" | "cfo" | "cto" | "operator" | "academic"`), `decision_ask`, `duration_minutes`, `slide_count_range`, `tone`, `brand_template_path`, `constraints`, `approved_by_user`, `approved_at`.
2. **`StorylineOutline` (`03_storyline.json`)**:
   `governing_thought`, `scqa: SCQAStructure | None`, `mece_branches: list[MECEBranch]` (each with `branch_id`, `title`, `hypothesis`, `economic_drivers`, `required_evidence`, `decision_impact`, `slide_ids`), `slides: list[SlideOutlineStub]` (`slide_id`, `section`, `action_title`, `evidence_ids`, `layout_hint`), `ghost_deck_narrative` (auto-assembled sequence of all `action_title` values), `approved_by_user`.
3. **`SlideCard` (`04_slide_cards.json`) — 8 Fields + Co-Source `SpeakerTrack`**:
   - **Screen Fields**:
     1. `slide_id` & `goal`
     2. `action_title`
     3. `key_message` (synthesized takeaway bullets / callout)
     4. `evidence_ids` (plus `modeled_assumptions: list[str]` if derived by calculation)
     5. `layout_type` (`cover`, `agenda_tracker`, `executive_summary`, `section_divider`, `chart_left_insight_right`, `two_column_comparison`, `table_analysis`, `kpi_dashboard`, `framework_diagram`, `process_chevron`, `quote_callout`, `action_summary`)
     6. `hierarchy` (`primary_focus`, `supporting_elements`, `footnote`)
     7. `keywords` (phrases to bold/accent)
     8. `visual_spec` (discriminated union: `NativeChartSpec | NativeTableSpec | KPIGridSpec | FrameworkDiagramSpec | TwoColumnSpec | ProcessFlowSpec | SVGVectorSpec | TextCardsSpec`) + `design_notes`
   - **Co-Source `SpeakerTrack`**:
     `opening_hook`, `transition_from_prev`, `placement_rationales` (why this chart/table is placed here and how to guide the audience's eye), `verbal_elaboration`, `timing_sec`, `anticipated_questions`.

#### Deterministic English `ConsultingLinter`
Executed automatically by `ca_save_storyline` and `ca_save_slide_cards`:
- **Action Title Check**: Rejects banned generic noun headings (`Overview`, `Background`, `Agenda`, `Summary`, `Market Analysis`, `Current State`, `Key Findings`, `Next Steps`, `Conclusion`, `Introduction`) on body slides; checks word count (`<=20` words, ideal 8-18) and presence of an assertion verb/predicate.
- **Ghost Deck Extraction**: Concatenates `action_title` across all slides for immediate human/agent logical coherence verification.
- **Numerical Grounding Check**: Extracts numeric tokens (`\d+%`, `$\d+`, multipliers `2.4x`, etc.) from `action_title`, `key_message`, and `visual_spec`; flags `UNVERIFIED_NUMBER` if the slide has neither `evidence_ids` nor `modeled_assumptions`.
- **Density & Rhythm Check**: Enforces word count limits per `layout_type` (default `<=95` body words on analytical slides), warns on `>2` consecutive slides sharing the same `layout_type`, and validates `sum(timing_sec)` within `+/-15%` of `duration_minutes * 60` assuming **140 WPM** (130-150 WPM English executive range).

---

### 3.3 Template Inspector, Native OOXML Renderer & Atomic Patch (`src/ca/render/`)

#### `TemplateInspector` (`template_inspector.py`)
Parses any corporate `.pptx` (or built-in `mbb_default.pptx`) to produce `template_profile.json`:
- Slide dimensions (width/height in EMU; default `13.333" x 7.5"` 16:9 widescreen).
- Theme colors (`dk1`, `lt1`, `accent1..accent6`), heading & body font families.
- Layout catalog: maps each `slideLayout` index/name to semantic roles and extracts exact placeholder bounding boxes (`x`, `y`, `w`, `h`) for `title`, `kicker`, `body`, `footer`, and `slide_number`.

#### Built-in 16:9 English MBB Master (`build_mbb_master.py`)
Deterministic Python generator producing `src/ca/templates/mbb_default.pptx`:
- **Typography**: Clean Latin hierarchy — `Segoe UI` (fallback `Arial`): Title `20pt Bold` (max 2 lines), Kicker `9.5pt Bold Uppercase`, Section Header `14pt Bold`, Body `11.5pt Regular`, Data/Table `10pt`, Footnote `8.5pt Regular`.
- **Palette**: Primary Navy `#0B2545`, Slate Text `#334155`, Accent Cyan `#0284C7`, Muted Border `#CBD5E1`, Soft Card Fill `#F1F5F9`, Positive Green `#0F766E`, Alert Coral `#B91C1C`.
- **Safe Canvas Zones**:
  - Top Kicker (`y=0.32"`, `h=0.25"`)
  - Action Title (`y=0.55"`, `h=0.82"`) + thin horizontal rule (`y=1.42"`)
  - Content Safe Zone (`x=0.60"` to `12.73"`, `y=1.55"` to `6.82"`)
  - Standardized Footer (`y=6.98"`, `h=0.32"`): `"Source: ..."` left-aligned, slide number right-aligned.

#### PEI L3 Native Rendering Modules
- **`ooxml_builder.py`**: Renders each `SlideCard` into its matched layout, tags every created shape/frame with `ca_id` in `<p:cNvPr descr="ca_id=...">`, attaches `Source:` footer from `evidence_ids`, and writes structured `SpeakerTrack` text into `slide.notes_slide.notes_text_frame`.
- **`chart_builder.py`**: Uses `python-pptx` `CategoryChartData` / `XyChartData` to embed genuine Excel workbooks inside `.pptx`:
  - Supports `column_clustered`, `column_stacked`, `bar_clustered`, `line`, `combo_bar_line`, `scatter`, and **consulting `waterfall` bridge** (implemented via stacked base-offset + positive/negative delta series with transparent base series so bars remain native Excel-driven OOXML charts).
- **`table_builder.py`**: Renders native `GraphicFrame` tables with `#0B2545` header row, alternating `#F8FAFC` zebra rows, explicit column widths, and right-aligned numeric cells.
- **`diagram_builder.py` & `svg_to_ooxml.py`**: Renders crisp native shapes for `2x2` matrices, Chevron process chains, KPI hero metric bands, pyramids, timelines, and converts controlled geometric SVGs (via `svgpathtools` + OOXML freeform/path builders) into editable PowerPoint shapes.

#### Atomic JSON Patcher (`patcher.py`)
Executes surgical updates on an existing `.pptx` by `slide_id` / `ca_id` without regenerating the deck:
- Backups `<deck>.pptx` to `.ca/<project_id>/backups/` prior to mutation.
- Supported ops: `set_text`, `set_font_size`, `move_resize`, `set_color`, `update_table_cell`, `update_chart_series`, `update_notes`, `delete_element`, `rerender_slide`.
- Automatically runs `validate_ooxml_package` and `geometry_audit` after applying patches.

---

### 3.4 Dual-Layer QA, Preview Rendering & Delivery Exporter (`src/ca/qa/`, `src/ca/delivery/`)

1. **OOXML Integrity Validator (`ooxml_validator.py`)**: Opens the `.pptx` ZIP archive, verifies XML well-formedness, checks `.rels` targets and `presentation.xml` slide IDs, and validates chart/table XML structures.
2. **Layer 1 Geometry Audit (`geometry_audit.py`)**:
   - Scans bounding boxes of all shapes per slide in EMU.
   - Detects non-container shape overlaps (`IoU / intersection > threshold`), out-of-bounds/margin clipping (`<0.40"` horizontal or footer collision), missing `action_title` / `Source:` footer, and **Latin text overflow** using `Pillow` `ImageFont.getlength` word-wrap simulation against each box's width/height.
   - Emits `AuditIssue` entries containing `slide_id`, `ca_id`, `severity`, `description`, and suggested `SlidePatch`.
3. **Layer 2 Preview Renderer (`preview_renderer.py`)**:
   - **Windows Primary**: Uses `comtypes.client` to launch `PowerPoint.Application` invisibly, export each slide at `1920x1080` PNG, enforce a per-deck timeout, and explicitly `Quit()` + terminate orphaned `POWERPNT.EXE` instances spawned by the call.
   - **Cross-Platform Fallback**: Invokes `soffice --headless --convert-to pdf` and rasterizes pages via `pypdfium2`.
   - **Contact Sheet Assembly**: Uses `Pillow` to stitch all slide PNGs into a labeled `3xN` panoramic `contact_sheet.png` for holistic visual inspection.
4. **Delivery Exporter (`exporter.py`)**:
   Writes `deliverables/`:
   - `<deck_name>.pptx`
   - `speaker_script.md` (slide-by-slide time budget, transitions, `Placement Rationales`, talk track, anticipated Q&A)
   - `executive_qa.md` (populated from `exec-qa-critic` findings)
   - `traceability_matrix.md` (auto-generated from `04_slide_cards.json` + `evidence.jsonl` mapping slide -> Action Title -> key claims/metrics -> `EV-xxx` source location)

---

## 4. MCP Server Tool Contract (`src/ca/mcp_server.py`)

Exposed via `FastMCP("consultant_agent")` over stdio (`ca mcp`) and mirrored 1:1 in `ca` CLI:

| MCP Tool | Key Inputs | Returns / Output | Gate / Precondition |
| :--- | :--- | :--- | :--- |
| `ca_init_project` | `workspace_dir`, `project_id?`, `topic?` | `project_id`, `.ca/<id>/` paths, triage status | None |
| `ca_ingest` | `project_id`, `paths: list[str]` | Counts by format, created `EV-xxx` summary, asset paths | Initialized project |
| `ca_search_evidence` | `project_id`, `query`, `top_k`, `filters?` | Ranked `EvidenceItem` list with exact locations | Ingested evidence |
| `ca_inspect_template` | `project_id`, `template_path?` | `template_profile.json` (palette, fonts, layouts, slots) | Initialized project |
| `ca_save_brief` | `project_id`, `brief: RequirementBrief` | Saved status; locks `brief` if `approved_by_user=True` | Initialized project |
| `ca_save_storyline` | `project_id`, `storyline: StorylineOutline` | `ConsultingLinter` report + `ghost_deck_narrative`; locks if approved | `brief_locked` (unless fast-lane flag) |
| `ca_save_slide_cards` | `project_id`, `cards: list[SlideCard]` | Validation & grounding lint report (`UNVERIFIED_NUMBER`, density, WPM) | `storyline_locked` (or fast-lane) |
| `ca_render_deck` | `project_id`, `output_name?`, `theme?` | `.pptx` path, `ca_id` element map, OOXML validation result | `brief_locked` & `storyline_locked` (or fast-lane) |
| `ca_save_decision_audit` | `project_id`, `audit: DecisionAudit` | Saved `02b_decision_audit.json` status & gate summary | `storyline_locked` (or fast-lane) |
| `ca_save_data_model` | `project_id`, `data_model: DataModelBundle` | `ConsultingLinter` data-model report (`OPEN_PLACEHOLDER`, `BROKEN_FORMULA_REF`, `T4_SOURCE_DISALLOWED`) | Initialized project |
| `ca_audit_and_preview` | `project_id`, `pptx_path?` | `AuditIssue[]`, per-slide PNG paths, `contact_sheet.png` path | Existing `.pptx` |
| `ca_patch_slide` | `project_id`, `pptx_path`, `patches: list[SlidePatch]` | Updated `.pptx` path, backup path, post-patch audit summary | Existing `.pptx` |
| `ca_export_delivery` | `project_id`, `pptx_path`, `qa_findings?` | Paths to final `.pptx`, `<deck>-sources.xlsx`, `speaker_script.md`, `executive_qa.md`, `traceability_matrix.md` | Validated `.pptx` |

---

## 7. `v0.2` Extensions (`hire-your-mck` Synthesis)

1. **Zero-Fabrication Data & Audit Layer (`src/ca/schemas/data_model.py`)**:
   - `DataModelBundle` holds `DataPoint[]` (with `SourceTier`, `CalcSpec`, `SensitivityRange`, and `placeholder=True` `"?"` flags) and `DataRequirement[]`.
   - `DecisionAudit` (`02b_decision_audit.json`) captures constraints, strongest alternative, failure threshold, base vs. stress case headlines, and 2–5 decision gates before Slide Card generation.
2. **Paired Per-Slide Excel Databook (`src/ca/delivery/xlsx_databook.py`)**:
   - Emits `<deck>-sources.xlsx` with `Index` (`=SUM(...)`), `Calculations` (topologically ordered live Excel formulas from `CalcSpec`), and per-slide sheets (`p2 (s02)`, ...) with clickable URLs, source grades (`A`/`B`/`C`/`E`), and amber `MISSING (?)` rows.
3. **7 Neutral Themes & 14 Empirical OOXML Archetypes (`src/ca/render/themes.py`, `src/ca/render/archetypes_builder.py`)**:
   - Supports `navy`, `crimson`, `forest`, `mono`, `vivid`, `slate`, and `terracotta` palettes/fonts alongside custom corporate `.pptx` templates.
   - Adds native OOXML builders for `harvey_table`, `heatmap`, `bar_table`, `dumbbell`, `marimekko`, `donut_grid`, `from_to`, `issue_tree`, `calculation_bridge`, `estimate_model`, `numbered_levers`, `case_example`, `timeline_roadmap`, and `initiative_one_pager`, plus automatic `ILLUSTRATIVE — DATA NEEDED` corner stickers on `?` slides and `so_what` / `basis_strip` bands.

---

## 5. Subagent & Context Hygiene Protocol

1. **Image Isolation Rule (`rules/AGENTS.md` + `ca-deck-orchestrator` + `ca-deck-polisher`)**:
   - The main agent **must never** call `read_file` on slide PNGs or `contact_sheet.png` directly, preventing multimodal cache invalidation and latency spikes.
   - Instead, the main agent passes `contact_sheet.png`, `04_slide_cards.json`, and any Layer-1 `AuditIssue[]` to the read-only **`vlm-layout-critic`** subagent.
2. **Two-Step Visual Review Inside `vlm-layout-critic`**:
   - Step A: Inspect `contact_sheet.png` to evaluate deck-wide visual rhythm, color consistency, and spot outlier slides.
   - Step B: Inspect individual `slide_XX.png` images only for slides flagged by Step A or Layer-1 geometry audit.
   - Output: Text-only Markdown scorecard (1-10 per slide; pass threshold `>=7.0`) plus exact `ca_patch_slide` JSON operations. The main agent applies patches and runs at most **2 repair cycles**.
3. **Executive Red-Team Audit (`exec-qa-critic`)**:
   - Receives `03_storyline.json`, `04_slide_cards.json`, `traceability_matrix` draft, and retrieved `EV-xxx` records.
   - Outputs structured Board/CFO challenges grouped by slide with severity (`high` / `medium`), discrepancy details, and suggested evidence-backed answers for `ca_export_delivery`.

---

## 6. Security, Licensing & Risk Controls

- **Zero Unauthenticated Network Endpoints**: `ca mcp` communicates exclusively over local stdio (`stdin`/`stdout`), avoiding all unauthenticated HTTP/static-secret exposures documented in Presenton issues `#972/#973/#974`.
- **Permissive Dependency Guarantee**: Core dependencies (`fastmcp`, `pydantic`, `python-pptx`, `opendockit`, `kreuzberg`, `openpyxl`, `lxml`, `Pillow`, `svgpathtools`, `pypdfium2`, `typer`, `rich`, `comtypes`) are MIT, Apache-2.0, or BSD licensed. GPL (`extract-msg`) is excluded; AGPL (`MinerU`) is never bundled in-process.
- **Enterprise Governance Hooks**: Every `EvidenceItem` carries `acl_tags` and every rendered claim carries `EV-xxx` provenance so future multi-user deployments can filter retrieval before prompt assembly.
- **PowerPoint COM Process Safety**: `preview_renderer.py` tracks PIDs / COM teardown inside `try...finally` blocks with hard timeouts to prevent leaked background `POWERPNT.EXE` processes.
