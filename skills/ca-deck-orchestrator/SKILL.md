---
name: ca-deck-orchestrator
description: End-to-end English consulting presentation orchestrator featuring a 3-checkpoint MCQ workflow, zero-fabrication '?' placeholders, paired per-slide Excel source workbooks, 7 themes, 26+ empirical OOXML archetypes, isolated VLM visual QA, and executive Q&A rehearsal.
---

# Consultant Agent — Full 9-Stage Deck Orchestrator (v0.2)

Use this skill when building an English presentation from sparse prompts, mixed files (`.pptx`, `.eml`, `.msg`, `.zip`, `.docx`, `.pdf`, `.xlsx`, `.csv`, `.md`), or existing analyses.

## Mandatory Invariants
1. **Strict English-Only**: Every slide title, chart label, Excel sheet, footnote, speaker note, and delivery file must be written in crisp executive English.
2. **Zero Fabrication (`?` Placeholder Rule)**: Never invent an illustrative or round number. Unverified figures become explicit `"?"` (`placeholder=True`) DataPoints plus `DataRequirement` records, triggering an automatic `ILLUSTRATIVE — DATA NEEDED` sticker on the slide and an amber `MISSING (?)` row in `<deck>-sources.xlsx`.
3. **Multiple-Choice Checkpoints (3 Checkpoints)**: Ask checkpoint questions as selectable multiple-choice options (recommended option first, marked `(Recommended)`), never open-ended essays.
4. **Image Isolation Rule**: **Never** read `contact_sheet.png` or `slide_XX.png` inside the main conversation. Always delegate visual inspection to the read-only `vlm-layout-critic` subagent.

## Engagement Workflow

### Phase 0–1: Silent Pre-Research (`Materials`)
1. Call `ca_init_project(workspace_dir, project_id, topic)`.
2. If files or directories are supplied, call `ca_ingest(workspace_dir, project_id, paths)` to extract `EV-xxx` provenance records.
3. Call `ca_inspect_template(workspace_dir, project_id, template_path?)`.

### Checkpoint 1 · Brief MCQ (`Structure`) — Skip items already answered
Present these questions together as multiple choice (recommended option first):
1. **Engagement Mode**: `deck_detailed` — full sourced deck *(Recommended)* · `deck_flow` — skeleton ghost deck with `?` placeholders · `compile` — re-layout existing finished analysis without changing meaning · `single_slide` — one exhibit slide.
2. **Source Material**: Upload/ingest files · Already pasted notes · Search web · Leave numbers as `?` placeholders.
3. **Audience & Decision Ask**: 2–3 tailored options (e.g., `Board / CEO: approve or reject` · `CFO: capital & margin review` · `Leadership: align on execution`).
4. **Theme / Template**: `navy` *(Recommended: deep navy + blue)* · `crimson` · `forest` · `mono` · `vivid` · `slate` · `terracotta` · or custom `.pptx` Slide Master.

**PAUSE for confirmation**, then call `ca_save_brief(..., brief={..., "approved_by_user": true})`.

### Step 1: Storyline & Zelazny Archetype Routing (`Storyline`)
Build `StorylineOutline` **before** heavy data collection:
- One **Governing Thought**, `SCQA` (or scenario spine), `MECEBranch[]` with `economic_drivers`, and slide-by-slide **Action Titles** (8–18 words, active verb, zero generic noun labels like `Overview` or `Summary`).
- Route each slide title to an empirical archetype using Zelazny's comparison table in `ca-storyline` (`bar_table`, `heatmap`, `dumbbell`, `marimekko`, `donut_grid`, `waterfall`, `from_to`, `issue_tree`, `calculation_bridge`, `estimate_model`, `numbered_levers`, `case_example`, `timeline_roadmap`, `initiative_one_pager`, etc.).
- Validate with `ca_save_storyline(..., storyline={..., "approved_by_user": false})`.

### Checkpoint 2 · Storyline MCQ (Approve Before Data Collection)
Show the Executive Summary + Ghost Deck Action Titles + routed archetypes. Ask as multiple choice:
- `Looks right, gather data and build (Recommended)` · `Change story or slide order` · `Add or drop slides` · `Change audience or decision ask`

**PAUSE for confirmation**, then lock with `ca_save_storyline(..., approved_by_user=true)`.

### Step 2: Zero-Fabrication Data Collection (`ca_save_data_model`)
1. Query local `EV-xxx` records via `ca_search_evidence`; search web only for missing gaps (prefer **T1/T2** primary sources; reject **T4** blogs/aggregators; verify verbatim `excerpt` and `locator`).
2. Record calculated metrics as `CalcSpec` (`sum`, `diff`, `mul`, `div`, `ratio`, `pct_change`, `cagr`, `custom_excel`) so `<deck>-sources.xlsx` generates live recalculating Excel formulas.
3. Any unresolved number becomes a `DataPoint(placeholder=True, value="?")` + `DataRequirement`.
4. Call `ca_save_data_model`.

### Step 2b: Pre-Slide Decision Audit (`exec-qa-critic` Mode A)
For `deck_detailed` (`>= 4` content slides), invoke **`exec-qa-critic`** in **Mode A (Step 2b)** against raw evidence and the storyline to stress-test constraints/known costs, the strongest alternative, failure threshold sensitivity, base vs. stress case, and 2–5 quantitative decision gates. Persist via `ca_save_decision_audit`.

### Checkpoint 3 · Missing Data MCQ (Only if `?` Placeholders Remain)
- In `deck_flow`, keep `?` placeholders intentionally.
- In `deck_detailed`, list every open `?` and ask one multiple-choice question per gap:
  1. Use sourced benchmark / estimate with explicit basis *(Recommended when defensible)*
  2. Upload or paste the internal figure
  3. Search wider web sources
  4. Keep as `?` (`ILLUSTRATIVE — DATA NEEDED`)

### Step 3: Slide Cards & PEI L3 Rendering (`Slides -> Charts -> Visuals -> Speaker Notes`)
1. Author 8-field `SlideCard[]` + co-source 130–150 WPM `SpeakerTrack[]`. Vary `conclusion_device` (`none`, `takeaway_sidebar`, `callout`, `so_what_bar`, `so_what_line` — never `>40%` or 3 consecutive callouts/bars).
2. Call `ca_save_slide_cards` and resolve any `ERROR` lint findings.
3. Call `ca_render_deck(workspace_dir, project_id, theme=...)`.

### Step 4–5: Dual-Layer Visual QA, Executive Q&A & Delivery Export (`Review -> Export`)
1. Call `ca_audit_and_preview(workspace_dir, project_id, render_images=true)`.
2. Delegate `contact_sheet.png` + flagged `slide_XX.png` paths to **`vlm-layout-critic`** (`>= 7.0 / 10` gate); apply text-only `SlidePatch[]` fixes via `ca_patch_slide` (max 2 rounds).
3. Invoke **`exec-qa-critic`** in **Mode B** for slide-by-slide Q&A preparation.
4. Call `ca_export_delivery` to emit the 5-file bundle under `.ca/<project_id>/deliverables/`:
   - `<deck>.pptx`
   - `<deck>-sources.xlsx` (paired per-slide audit workbook with live `Calculations` formulas)
   - `speaker_script.md`
   - `executive_qa.md`
   - `traceability_matrix.md`
