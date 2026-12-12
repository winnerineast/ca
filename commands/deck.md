---
description: Launch the full 9-stage Consultant Agent presentation workflow (Materials -> Storyline -> Native PPTX -> VLM QA -> Executive Q&A).
argument-hint: "[topic or file paths]"
---

Follow the `ca-deck-orchestrator` skill strictly in English.

User request / context: $ARGUMENTS

Execute the 8-phase SOP:
1. Silent pre-research (`ca_init_project`, `ca_ingest` if materials exist, `ca_inspect_template`).
2. Pause at Hard Stop 1 for requirement confirmation (`ca_save_brief`).
3. Research and pause at Hard Stop 2 for Storyline & Ghost Deck approval (`ca_save_storyline`).
4. Build 8-field `SlideCard` specs + 130–150 WPM `SpeakerTrack` (`ca_save_slide_cards`) and render native `.pptx` (`ca_render_deck`).
5. Run `ca_audit_and_preview` and delegate visual review to `vlm-layout-critic` (never read PNGs directly in the main thread). Apply atomic `ca_patch_slide` fixes as needed.
6. Delegate red-team Q&A review to `exec-qa-critic` and export the 4-file bundle via `ca_export_delivery`.
