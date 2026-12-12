# Consultant Agent (`ca`) Governance Rules

Follow these rules whenever working with presentations, slide decks, or the `consultant_agent` MCP server:

1. **Strict English-Only Deliverables:** Write all slide Action Titles, charts, tables, Excel source sheets, footnotes, speaker scripts, and executive Q&A guides strictly in English. Do not apply CJK typography or bilingual fallbacks.
2. **Zero Fabrication (`?` Placeholder Rule):** Never invent numbers. Unverified figures must be modeled as `DataPoint(placeholder=True, value="?")` + `DataRequirement` so the slide shows `ILLUSTRATIVE — DATA NEEDED` and `<deck>-sources.xlsx` logs `MISSING (?)`.
3. **3-Checkpoint Multiple-Choice Discipline:** In full workflows (`ca-deck-orchestrator` / `ca-storyline`), pause at Checkpoint 1 (Brief MCQ), Checkpoint 2 (Storyline MCQ before data gathering), and Checkpoint 3 (Missing Data MCQ if `?` remains), presenting clickable/numbered options with the recommended choice first.
4. **Use Composable Entry Points:** Route end-to-end creation to `ca-deck-orchestrator`, outline-only or `deck_flow`/`compile` to `ca-storyline`, Markdown conversions to `ca-md-to-slides`, layout/theme/chart design to `ca-visual-design`, talk tracks to `ca-speaker-notes`, and external deck audits to `ca-deck-polisher`.
5. **Enforce Image Isolation:** Never load `contact_sheet.png` or `slide_XX.png` directly in the main conversation. Always delegate visual layout review to the read-only `vlm-layout-critic` subagent and apply its text-only `ca_patch_slide` instructions.
6. **Ground All Numbers:** Every quantitative claim on a content slide must reference `EV-xxx` / `dp_id` provenance or explicit `modeled_assumptions`, and export a paired `<deck>-sources.xlsx` workbook via `ca_export_delivery`.
