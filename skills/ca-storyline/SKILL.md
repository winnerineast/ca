---
name: ca-storyline
description: Build and stress-test presentation structure, Minto Pyramid / SCQA / MECE hypothesis trees, Zelazny message-to-archetype routing, skeleton (deck_flow) and compile modes, and Ghost Deck Action Titles before designing slides.
---

# Consultant Agent — Structure, Storyline & Zelazny Routing (v0.2)

Use this skill when planning deck architecture, running `deck_flow` (skeleton ghost deck), re-laying out an existing analysis (`compile`), or refining Action Titles before rendering.

## Zelazny Message-to-Archetype Routing Table
Choose the archetype by what the Action Title compares or proves:

| Action Title Intent | Signal Words | First Choice | Alternative |
| :--- | :--- | :--- | :--- |
| Ranking / A > B | largest, top, gap | `chart_left_insight_right` (bar) | `kpi_dashboard` (`<=3` items) |
| Trend over time | grew, fell, since | `chart_left_insight_right` (line/column) | `timeline_roadmap` |
| Bridge / drivers A -> B | bridge, contribution, uplift | `chart_left_insight_right` (waterfall) | `calculation_bridge` |
| Two-dimensional market split | segment x player, share by size | `marimekko` | `chart_left_insight_right` (stacked) |
| Share of a whole | % share, one in four | `donut_grid` | `kpi_dashboard` |
| Multi-measure scorecard | trails on, across metrics | `heatmap` | `bar_table` |
| Qualitative capability check | readiness, criteria, verdict | `harvey_ball_table` | `two_column_comparison` |
| Before/after or peer gap | narrowed, gap widest | `dumbbell` | `from_to` |
| Transformation shift | from ... to, shift | `from_to` | `process_chevron` |
| Cause / driver breakdown | breaks down into, drivers | `issue_tree` | `framework_diagram` (pyramid) |
| Step-by-step sizing / estimate | uplift, worth, at today's pace | `calculation_bridge` | `estimate_model` (tornado) |
| Sensitivity / risk threshold | holds unless, depends on | `estimate_model` | `kpi_dashboard` |
| Execution actions & impact | levers, initiatives | `numbered_levers` | `initiative_one_pager` |
| Phased schedule | Q1–Q4, milestones, launch | `timeline_roadmap` | `process_chevron` |
| Proven elsewhere | case study, benchmark | `case_example` | `quote_callout` |

## Workflow
1. **Pre-Research**: Call `ca_init_project` and `ca_ingest` / `ca_search_evidence` if files exist.
2. **Checkpoint 1 (Brief MCQ)**: Confirm `engagement_mode` (`deck_detailed`, `deck_flow`, `compile`, `single_slide`), audience, decision ask, and theme via multiple choice; save with `ca_save_brief`.
3. **Draft & Lint Storyline**: Build `StorylineOutline` (Minto Governing Thought, SCQA/scenario spine, MECE branches, Action Titles, and routed `layout_hint`s) and call `ca_save_storyline`.
4. **Ghost Deck Test (Checkpoint 2 MCQ)**: Present the sequential Action Titles + archetypes alone. Lock with `approved_by_user=True` once confirmed.
   - In **`deck_flow`**, proceed straight to `ca_save_data_model` (using `?` placeholders) and `ca_render_deck` to deliver a `?`-tagged skeleton `.pptx` + `-sources.xlsx`.
   - In **`compile`**, map every existing finding strictly onto slides without inventing or altering conclusions.
