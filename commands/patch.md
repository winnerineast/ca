---
description: Apply surgical element-level JSON Patch edits to an existing .pptx deck by slide_id and ca_id without regenerating the layout.
argument-hint: "<project_id> <edit instructions>"
---

Use the `consultant_agent` MCP tools (`ca_audit_and_preview`, `ca_patch_slide`) to execute targeted element-level edits in English.

Target & instructions: $ARGUMENTS

1. Inspect `.ca/<project_id>/` state or run `ca_audit_and_preview(..., render_images=false)` to locate exact `slide_id` and `ca_id` tags.
2. Construct minimal `SlidePatch` operations (`set_text`, `set_font_size`, `move_resize`, `set_color`, `update_table_cell`, `update_chart_series`, `update_notes`, `delete_element`, `rerender_slide`) and execute `ca_patch_slide`.
3. Verify `ooxml_valid == true` and zero new geometry regressions.
