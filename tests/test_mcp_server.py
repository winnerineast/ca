"""End-to-end FastMCP protocol smoke test across all 11 ca_* tools."""

from __future__ import annotations

import json
from pathlib import Path

from fastmcp import Client

from ca.mcp_server import mcp


def _parse_tool_result(result) -> dict:
    if hasattr(result, "data") and isinstance(result.data, dict):
        return result.data
    if hasattr(result, "content") and result.content:
        return json.loads(result.content[0].text)
    raise AssertionError(f"Unexpected tool result payload: {result}")


async def test_mcp_all_11_tools_end_to_end(tmp_path: Path) -> None:
    workspace = tmp_path / "ws"
    workspace.mkdir()
    src_md = tmp_path / "brief_notes.md"
    src_md.write_text(
        "# Q1 Pricing Reform\n\n"
        "## Findings\n"
        "Top 15% enterprise accounts consume 68% of API compute.\n"
        "Three-tier hybrid pricing adds $14.2M EBITDA in FY27.\n",
        encoding="utf-8",
    )

    async with Client(mcp) as client:
        tools = await client.list_tools()
        names = {t.name for t in tools}
        expected = {
            "ca_init_project",
            "ca_ingest",
            "ca_search_evidence",
            "ca_inspect_template",
            "ca_save_brief",
            "ca_save_decision_audit",
            "ca_save_storyline",
            "ca_save_data_model",
            "ca_save_slide_cards",
            "ca_render_deck",
            "ca_audit_and_preview",
            "ca_patch_slide",
            "ca_export_delivery",
        }
        assert expected.issubset(names)

        # 1. Init
        r_init = _parse_tool_result(
            await client.call_tool(
                "ca_init_project",
                {"workspace_dir": str(workspace), "project_id": "e2e-demo", "topic": "Pricing Reform"},
            )
        )
        assert r_init["project_id"] == "e2e-demo"

        # 2. Ingest
        r_ing = _parse_tool_result(
            await client.call_tool(
                "ca_ingest",
                {"workspace_dir": str(workspace), "project_id": "e2e-demo", "paths": [str(src_md)]},
            )
        )
        assert r_ing["items_added"] >= 1

        # 3. Search evidence
        r_search = _parse_tool_result(
            await client.call_tool(
                "ca_search_evidence",
                {"workspace_dir": str(workspace), "project_id": "e2e-demo", "query": "EBITDA 14.2M"},
            )
        )
        assert r_search["count"] >= 1
        ev_id = r_search["items"][0]["evidence_id"]

        # 4. Inspect template
        r_tpl = _parse_tool_result(
            await client.call_tool(
                "ca_inspect_template",
                {"workspace_dir": str(workspace), "project_id": "e2e-demo"},
            )
        )
        assert round(r_tpl["slide_width_in"], 2) == 13.33

        # 5. Save Brief (Hard Stop 1 approved, slate theme)
        r_brief = _parse_tool_result(
            await client.call_tool(
                "ca_save_brief",
                {
                    "workspace_dir": str(workspace),
                    "project_id": "e2e-demo",
                    "brief": {
                        "topic": "Q1 Pricing Reform",
                        "scenario_mode": "consulting",
                        "engagement_mode": "deck_detailed",
                        "theme": "slate",
                        "audience_persona": "CFO",
                        "audience_granularity": "cfo",
                        "decision_ask": "Approve Q1 launch",
                        "duration_minutes": 10,
                        "approved_by_user": True,
                    },
                },
            )
        )
        assert r_brief["locked"] is True

        # 5b. Save Decision Audit (Step 2b)
        r_da = _parse_tool_result(
            await client.call_tool(
                "ca_save_decision_audit",
                {
                    "workspace_dir": str(workspace),
                    "project_id": "e2e-demo",
                    "audit": {
                        "constraints_and_known_costs": ["$1.5M retention credit budget"],
                        "strongest_alternative": "Flat 10% across-the-board price hike",
                        "alternative_comparison": "Flat hike misses API overage leakage",
                        "failure_threshold": "Holds while enterprise churn stays below 3.0%",
                        "base_case_headline": "+$14.2M EBITDA",
                        "stress_case_headline": "+$9.8M EBITDA",
                        "holds_in_stress_case": True,
                    },
                },
            )
        )
        assert r_da["decision_audit_completed"] is True

        # 6. Save Storyline (Hard Stop 2 approved)
        r_story = _parse_tool_result(
            await client.call_tool(
                "ca_save_storyline",
                {
                    "workspace_dir": str(workspace),
                    "project_id": "e2e-demo",
                    "storyline": {
                        "governing_thought": "Hybrid usage pricing unlocks $14.2M EBITDA in FY27.",
                        "slides": [
                            {
                                "slide_id": "s01",
                                "section": "Cover",
                                "action_title": "Q1 Enterprise Pricing Reform",
                                "layout_hint": "cover",
                                "is_structural_slide": True,
                            },
                            {
                                "slide_id": "s02",
                                "section": "Value",
                                "action_title": "Tiered API metering unlocks $14.2M EBITDA within 12 months",
                                "evidence_ids": [ev_id],
                                "layout_hint": "chart_left_insight_right",
                            },
                        ],
                        "approved_by_user": True,
                    },
                },
            )
        )
        assert r_story["locked"] is True
        assert r_story["lint_report"]["passed"] is True

        # 6b. Save DataModelBundle
        r_dm = _parse_tool_result(
            await client.call_tool(
                "ca_save_data_model",
                {
                    "workspace_dir": str(workspace),
                    "project_id": "e2e-demo",
                    "data_model": {
                        "data_points": [
                            {
                                "dp_id": "DP-001",
                                "label": "FY26 Base EBITDA",
                                "value": 24.0,
                                "unit": "$M",
                                "evidence_id": ev_id,
                                "excerpt": "Base EBITDA $24.0M",
                                "used_in": "s02",
                            }
                        ]
                    },
                },
            )
        )
        assert r_dm["data_point_count"] == 1
        assert r_dm["lint_report"]["passed"] is True

        # 7. Save SlideCards
        r_cards = _parse_tool_result(
            await client.call_tool(
                "ca_save_slide_cards",
                {
                    "workspace_dir": str(workspace),
                    "project_id": "e2e-demo",
                    "cards": [
                        {
                            "slide_id": "s01",
                            "kicker": "BOARD MEMO",
                            "goal": "Cover",
                            "action_title": "Q1 Enterprise Pricing Reform",
                            "layout_type": "cover",
                            "visual_spec": {"kind": "text_cards", "subtitle": "CFO Review"},
                            "speaker_track": {"timing_sec": 30},
                        },
                        {
                            "slide_id": "s02",
                            "kicker": "EBITDA IMPACT",
                            "goal": "Prove EBITDA bridge",
                            "action_title": "Tiered API metering unlocks $14.2M EBITDA within 12 months",
                            "key_message": ["Top 15% accounts drive 68% of compute load."],
                            "evidence_ids": [ev_id],
                            "layout_type": "chart_left_insight_right",
                            "visual_spec": {
                                "kind": "chart",
                                "chart_type": "column_clustered",
                                "categories": ["FY26", "FY27E"],
                                "series": [{"name": "EBITDA ($M)", "values": [24.0, 38.2]}],
                                "takeaway_bullets": ["+$14.2M net uplift."],
                            },
                            "speaker_track": {
                                "placement_rationales": "Highlight the +59% EBITDA step-change.",
                                "timing_sec": 60,
                            },
                        },
                    ],
                },
            )
        )
        assert r_cards["saved_count"] == 2
        assert r_cards["lint_report"]["passed"] is True

        # 8. Render Deck
        r_render = _parse_tool_result(
            await client.call_tool(
                "ca_render_deck",
                {"workspace_dir": str(workspace), "project_id": "e2e-demo"},
            )
        )
        assert r_render["ooxml_valid"] is True
        pptx_path = r_render["pptx_path"]

        # 9. Audit & Preview (skip PNGs in unit smoke test; PowerPoint COM tested in test_qa_and_preview.py)
        r_audit = _parse_tool_result(
            await client.call_tool(
                "ca_audit_and_preview",
                {
                    "workspace_dir": str(workspace),
                    "project_id": "e2e-demo",
                    "pptx_path": pptx_path,
                    "render_images": False,
                },
            )
        )
        assert r_audit["ooxml_valid"] is True

        # 10. Patch Slide
        r_patch = _parse_tool_result(
            await client.call_tool(
                "ca_patch_slide",
                {
                    "workspace_dir": str(workspace),
                    "project_id": "e2e-demo",
                    "pptx_path": pptx_path,
                    "patches": [
                        {
                            "slide_id": "s02",
                            "ca_id": "s02.title",
                            "op": "set_text",
                            "value": "Tiered API metering captures $14.5M EBITDA in FY27",
                        }
                    ],
                },
            )
        )
        assert r_patch["ooxml_valid"] is True

        # 11. Export Delivery Bundle
        r_export = _parse_tool_result(
            await client.call_tool(
                "ca_export_delivery",
                {
                    "workspace_dir": str(workspace),
                    "project_id": "e2e-demo",
                    "pptx_path": pptx_path,
                    "qa_findings": "# Executive Q&A\n\n## Slide 2\n- **Challenge**: Customer pushback?\n",
                },
            )
        )
        assert Path(r_export["pptx_path"]).exists()
        assert Path(r_export["sources_xlsx_path"]).exists()
        assert Path(r_export["speaker_script_path"]).exists()
        assert Path(r_export["executive_qa_path"]).exists()
        assert Path(r_export["traceability_matrix_path"]).exists()
