---
description: Audit and polish an existing .pptx presentation across logic flow, Action Titles, crowding/visual consistency, and executive Q&A.
argument-hint: "<pptx_path> [optional reference files]"
---

Follow the `ca-deck-polisher` skill strictly in English.

Target presentation: $ARGUMENTS

1. Initialize project and run `ca_ingest` on the `.pptx` (and any reference materials).
2. Run `ca_audit_and_preview(..., render_images=true)` to obtain OOXML validation, Layer-1 geometry audit, `contact_sheet.png`, and per-slide PNGs.
3. Run the Ghost Deck Test across all titles and propose Action Title upgrades.
4. Delegate `contact_sheet.png` and slide PNGs to `vlm-layout-critic` (never load PNGs in the main thread) and apply `ca_patch_slide` repairs.
5. Delegate red-team review to `exec-qa-critic` and export the polished bundle via `ca_export_delivery`.
