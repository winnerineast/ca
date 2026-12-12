---
name: ca-visual-design
description: Apply 7 executive themes or corporate Slide Masters and build 26+ native editable OOXML consulting visuals (charts, waterfalls, Harvey balls, heatmaps, bar-tables, dumbbells, Marimekko, donuts, issue trees, calculation bridges, tornado models, timelines).
---

# Consultant Agent — Visual Themes & Empirical Archetypes (v0.2)

Use this skill when selecting themes, mapping corporate `.pptx` templates, or rendering rich empirical consulting visuals.

## Seven Built-in Neutral Themes
- `navy` *(Default)*: Deep Navy `#0B2545` + Sky Blue `#0284C7` (`Segoe UI`)
- `crimson`: Charcoal `#1E293B` + Crimson `#B91C1C` (`Georgia` / `Arial`)
- `forest`: Deep Forest `#143D2B` + Emerald `#15803D` (`Segoe UI`)
- `mono`: High-contrast Black `#111827` + Cool Gray (`Arial`)
- `vivid`: Deep Indigo `#1E1B4B` + Violet `#6D28D9` (`Segoe UI`)
- `slate`: Steel Slate `#1E3A5F` + Amber `#D97706` (`Segoe UI`)
- `terracotta`: Espresso `#2D2424` + Terracotta `#C2410C` (`Georgia` / `Segoe UI`)

Pass `theme` to `ca_save_brief` or `ca_render_deck`. When a custom corporate `.pptx` is inspected via `ca_inspect_template` and no theme override is specified, corporate Slide Master colors and fonts are preserved automatically.

## 26+ Native Editable Primitives (`VisualSpec`)
- **Quantitative Charts**: `chart` (`column_clustered`, `column_stacked`, `bar_clustered`, `line`, `scatter`, `waterfall`), `donut_grid`, `dumbbell`, `marimekko`, `estimate_model` (driver table + native tornado chart).
- **Analytical Matrices & Tables**: `table`, `harvey_table`, `heatmap`, `bar_table`, `from_to`.
- **Strategy & Execution Frameworks**: `framework` (`matrix_2x2`, `pyramid`, `timeline`, `value_chain`), `process_flow`, `issue_tree`, `calculation_bridge`, `numbered_levers`, `case_example`, `timeline_roadmap`, `initiative_one_pager`, `kpi_grid`, `two_column`, `text_cards`, `svg_vector`.

## Conclusion Variety Discipline
- Vary slide closures across `none`, `takeaway_sidebar`, `callout`, `so_what_bar`, and `so_what_line`.
- Never place `callout` / `so_what_bar` / `so_what_line` on more than 40% of content slides or on 3 consecutive slides.
- Any slide referencing a `?` placeholder (`has_placeholders=True` or `DataPoint.placeholder=True`) automatically displays an amber `ILLUSTRATIVE — DATA NEEDED` corner sticker.
