---
name: ca-md-to-slides
description: Fast-lane conversion of structured Markdown documents, lecture notes, PRDs, or knowledge base articles directly into native editable PEI L3 PowerPoint decks and speaker scripts.
---

# Consultant Agent — Markdown-to-Slides Fast Lane

Use this skill when the user already has a well-structured Markdown file, outline, or course handout and wants a rapid native `.pptx` conversion without full Hard-Stop interviews.

## Workflow
1. Initialize project in fast-lane mode: `ca_init_project(workspace_dir, project_id, topic, fast_lane_mode=True)`.
2. Ingest the Markdown and supporting files: `ca_ingest(workspace_dir, project_id, paths)`. H1/H2/H3 headers are automatically chunked with parent-child hierarchy into `EV-xxx` items.
3. Inspect the target template (built-in English MBB master or user `.pptx`): `ca_inspect_template`.
4. Save a compact `RequirementBrief` via `ca_save_brief(..., fast_lane=True)`.
5. Synthesize each logical section into an 8-field `SlideCard` with `evidence_ids` referencing the ingested Markdown chunks:
   - Convert section headings into insight-driven **Action Titles**.
   - Map Markdown lists, tables, and steps into diverse `VisualSpec` primitives (`text_cards`, `table`, `process_flow`, `two_column`, `framework`, `chart`).
   - Populate `speaker_track` at 130–150 WPM.
6. Run `ca_save_slide_cards(..., fast_lane=True)` to verify grounding and pacing, then call `ca_render_deck(..., fast_lane=True)`.
7. Run `ca_audit_and_preview`, delegate visual check to `vlm-layout-critic` (patch via `ca_patch_slide` if needed), and export via `ca_export_delivery`.
