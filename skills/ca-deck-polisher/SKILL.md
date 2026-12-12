---
name: ca-deck-polisher
description: Audit and polish any new or external .pptx presentation across 4 dimensions (logic flow & Ghost Deck, Action Titles, crowding/geometry, visual consistency), running Contact Sheet VLM review, atomic JSON Patch repairs, and executive Q&A stress-testing.
---

# Consultant Agent — 4-Dimension Deck Polisher & Review

Use this skill when reviewing, diagnosing, or polishing an existing `.pptx` deck or running final quality assurance before executive delivery.

## Strict Image Isolation Rule
**Never** call `read_file` on `contact_sheet.png` or `slide_XX.png` inside the main conversation. Always pass rendered image paths to the isolated `vlm-layout-critic` subagent.

## 4-Dimension Polish Workflow
1. **Ingest & Baseline Audit**:
   - Call `ca_init_project` (or reuse project) and `ca_ingest` on the target `.pptx` (plus any reference evidence docs) so slide text, chart tables, and `notesSlides` are indexed.
   - Call `ca_audit_and_preview(workspace_dir, project_id, pptx_path, render_images=true)` to obtain:
     - OOXML package integrity status
     - Layer-1 geometry/overlap/Latin overflow `issues[]`
     - `contact_sheet_path` and `slide_png_paths`
2. **Dimension 1 & 2 — Logic Flow & Action Titles**:
   - Extract all slide titles in sequence (**Ghost Deck Test**). Identify gaps, missing transitions, or generic noun headings (`Overview`, `Background`, `Summary`).
   - Propose concrete Action Title rewrites grounded in `EV-xxx` evidence.
3. **Dimension 3 & 4 — Crowding & Visual Consistency (`vlm-layout-critic`)**:
   - Delegate `contact_sheet_path`, flagged `slide_png_paths`, and Layer-1 `issues[]` to **`vlm-layout-critic`**.
   - Require `>= 7.0 / 10` per slide. Apply returned text-only `SlidePatch[]` fixes via `ca_patch_slide` (`set_text`, `set_font_size`, `move_resize`, `set_color`, `update_table_cell`, `update_chart_series`, `delete_element`).
   - Re-run `ca_audit_and_preview` to verify repairs (maximum **2 repair rounds**).
4. **Executive Red-Team Q&A & Final Export**:
   - Delegate deck evidence + slides to **`exec-qa-critic`** for Board/CFO challenge questions.
   - Call `ca_export_delivery` to write the final `.pptx` and updated `speaker_script.md`, `executive_qa.md`, and `traceability_matrix.md`.
