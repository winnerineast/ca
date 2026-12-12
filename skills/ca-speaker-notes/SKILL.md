---
name: ca-speaker-notes
description: Write co-source English speaker notes, transitions, visual Placement Rationales, and 130-150 WPM time-calibrated talk tracks for new or existing .pptx presentations, syncing directly to native notesSlides and speaker_script.md.
---

# Consultant Agent — Co-Source Speaker Notes & Time Control

Use this skill when writing or upgrading speaker notes for a newly built deck or an existing external `.pptx` file.

## Design Principles
- **Never read the slide verbatim**: Keep on-slide bullets concise; put narrative context, bridge sentences, and hypothesis walk-throughs in the talk track.
- **Include Placement Rationales**: Explicitly state *why* each chart, table, or diagram appears on the slide and how the presenter should guide the audience's eyes (e.g., "Start with the Q3 drop on the left bar before pointing to the 420 bps callout").
- **Time Calibration (130–150 WPM)**: Match word count to each slide's `timing_sec` budget so the full deck lands cleanly inside the meeting window.

## Workflow
1. **For a New Project**: Populate `speaker_track` (`opening_hook`, `transition_from_prev`, `placement_rationales`, `verbal_elaboration`, `timing_sec`, `anticipated_questions`) inside each `SlideCard` and run `ca_save_slide_cards` (which verifies WPM pacing) -> `ca_render_deck` -> `ca_export_delivery`.
2. **For an Existing External `.pptx`**:
   - Call `ca_init_project` + `ca_ingest(..., paths=[pptx_path])` to extract all existing slide text, native chart tables, and any prior `notesSlides`.
   - Ask or confirm total target presentation duration (minutes) and audience persona.
   - Generate calibrated per-slide speaker notes structured as `[SLIDE sXX]`, `[TIMING]`, `[TRANSITION]`, `[VISUAL RATIONALE]`, `[TALK TRACK]`, `[ANTICIPATED Q&A]`.
   - Write notes directly into the `.pptx` using `ca_patch_slide` with `op: "update_notes"` for each slide.
   - Call `ca_export_delivery` to produce `speaker_script.md`.
