"""Paired per-slide Excel source workbook (<deck>-sources.xlsx) with live Calculations formulas."""

from __future__ import annotations

import re
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from ca.ingest.evidence_store import BM25EvidenceStore
from ca.schemas.data_model import DataModelBundle, DataPoint, SourceGrade, SourceTier
from ca.schemas.slide_card import LayoutType, SlideCard

SLIDE_COLS = [
    "Data Point",
    "Value",
    "Unit",
    "Period",
    "Source",
    "Source Type",
    "Tier",
    "Grade",
    "URL",
    "Excerpt",
    "Locator",
    "Accessed",
    "Used In",
    "How It Was Calculated",
    "Checks",
]
SLIDE_WIDTHS = [32, 13, 10, 12, 34, 13, 7, 8, 34, 42, 20, 13, 18, 36, 36]
GRADE_FILL = {
    "A": "E3F1E6",
    "B": None,
    "C": "FBE3E1",
    "E": "EEF3FB",
}
URL_COL = SLIDE_COLS.index("URL") + 1
GRADE_COL = SLIDE_COLS.index("Grade") + 1
STRUCTURAL_SLIDES = {LayoutType.COVER, LayoutType.AGENDA_TRACKER, LayoutType.SECTION_DIVIDER}


def _style_header_row(ws, row_idx: int, col_count: int, primary_hex: str) -> None:
    fill = PatternFill("solid", fgColor=primary_hex)
    font = Font(name="Segoe UI", size=10, bold=True, color="FFFFFF")
    align = Alignment(vertical="center", wrap_text=True)
    for col in range(1, col_count + 1):
        cell = ws.cell(row=row_idx, column=col)
        cell.font = font
        cell.fill = fill
        cell.alignment = align


def _grade_datapoint(dp: DataPoint) -> tuple[str, str]:
    if dp.calc or dp.derived_from:
        return SourceGrade.E.value, "Derived via live formula"
    if dp.placeholder or dp.value == "?":
        return "", "Missing data placeholder"
    if dp.source_tier == SourceTier.T4:
        return SourceGrade.C.value, "Weak T4 source; replace with T1/T2"
    if dp.source_tier in {SourceTier.T1, SourceTier.T2} and (dp.excerpt or dp.evidence_id):
        return SourceGrade.A.value, "Verified T1/T2 source"
    if dp.is_estimate:
        return SourceGrade.B.value, "Modeled estimate with explicit assumptions"
    return SourceGrade.B.value, "Secondary or partial citation"


def _toposort_dps(dps: list[DataPoint]) -> list[DataPoint]:
    by_id = {dp.dp_id: dp for dp in dps}
    ordered: list[DataPoint] = []
    visited: set[str] = set()

    def _visit(dp_id: str) -> None:
        if dp_id in visited or dp_id not in by_id:
            return
        visited.add(dp_id)
        dp = by_id[dp_id]
        deps = list(dp.derived_from)
        if dp.calc:
            deps.extend(dp.calc.args)
        for dep in deps:
            _visit(dep)
        ordered.append(dp)

    for dp in dps:
        _visit(dp.dp_id)
    return ordered


def _compile_excel_formula(dp: DataPoint, row_map: dict[str, int]) -> str | None:
    if not dp.calc:
        return None
    args = dp.calc.args
    cells = [f"C{row_map[a]}" for a in args if a in row_map]
    op = dp.calc.op

    if op == "sum" and cells:
        return f"=SUM({','.join(cells)})"
    if op == "diff" and len(cells) >= 2:
        return f"={cells[0]}-{'-'.join(cells[1:])}"
    if op == "mul" and len(cells) >= 2:
        return f"={'*'.join(cells)}"
    if op in {"div", "ratio"} and len(cells) >= 2:
        return f"=IF({cells[1]}=0,0,{cells[0]}/{cells[1]})"
    if op == "pct_change" and len(cells) >= 2:
        return f"=IF({cells[0]}=0,0,({cells[1]}-{cells[0]})/{cells[0]})"
    if op == "cagr" and len(cells) >= 2:
        n = dp.calc.periods or 1
        return f"=IF({cells[0]}<=0,0,({cells[1]}/{cells[0]})^(1/{n})-1)"
    if op == "custom_excel" and dp.calc.excel_expr:
        expr = dp.calc.excel_expr
        for dp_id, r_num in sorted(row_map.items(), key=lambda kv: len(kv[0]), reverse=True):
            expr = re.sub(rf"\b{re.escape(dp_id)}\b", f"C{r_num}", expr)
        return expr if expr.startswith("=") else f"={expr}"
    return None


def _build_calculations_sheet(
    wb: Workbook,
    data_model: DataModelBundle | None,
    primary_hex: str,
) -> dict[str, int]:
    """Build Calculations sheet with live recalculating Excel formulas; return dp_id -> row index."""
    ws = wb.create_sheet("Calculations")
    headers = ["DP ID", "Label", "Value / Live Formula", "Unit", "Period", "Formula", "Derived From", "Used In"]
    widths = [14, 34, 20, 10, 12, 32, 22, 18]
    ws.append(headers)
    _style_header_row(ws, 1, len(headers), primary_hex)
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    if not data_model or not data_model.data_points:
        ws.append(["—", "No CalcSpec metrics supplied", "", "", "", "", "", ""])
        return {}

    ordered = _toposort_dps(data_model.data_points)
    row_map: dict[str, int] = {}
    thin = Border(bottom=Side(style="thin", color="D5DBDF"))
    derived_fill = PatternFill("solid", fgColor="EEF3FB")

    for idx, dp in enumerate(ordered, start=2):
        row_map[dp.dp_id] = idx

    for idx, dp in enumerate(ordered, start=2):
        formula_str = _compile_excel_formula(dp, row_map)
        val_cell_content: object = formula_str if formula_str else ("?" if dp.placeholder else dp.value)
        ws.append(
            [
                dp.dp_id,
                dp.label,
                val_cell_content,
                dp.unit,
                dp.period,
                dp.formula,
                ", ".join(dp.derived_from),
                dp.used_in,
            ]
        )
        c_val = ws.cell(row=idx, column=3)
        if dp.unit == "%" and isinstance(val_cell_content, (int, float)):
            c_val.number_format = "0.0%"
        for col in range(1, len(headers) + 1):
            cell = ws.cell(row=idx, column=col)
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = thin
            if formula_str:
                cell.fill = derived_fill

    return row_map


def build_sources_workbook(
    cards: list[SlideCard],
    data_model: DataModelBundle | None,
    evidence_store: BM25EvidenceStore | None,
    output_path: str | Path,
    theme_primary_hex: str = "0B2545",
) -> Path:
    """Generate paired <deck>-sources.xlsx with Index, Calculations, and per-slide audit sheets."""
    primary = theme_primary_hex.lstrip("#").upper() or "0B2545"
    wb = Workbook()
    idx_ws = wb.active
    idx_ws.title = "Index"

    idx_headers = ["Page", "Slide ID", "Action Title", "Status", "Sourced Numbers", "Missing (?)", "Sheet"]
    idx_ws.append(idx_headers)
    _style_header_row(idx_ws, 1, len(idx_headers), primary)
    for col_letter, w in zip("ABCDEFG", [8, 12, 64, 22, 18, 15, 22]):
        idx_ws.column_dimensions[col_letter].width = w

    calc_rows = _build_calculations_sheet(wb, data_model, primary)
    dp_by_id = {dp.dp_id: dp for dp in data_model.data_points} if data_model else {}
    reqs_by_slide: dict[str, list] = {}
    if data_model:
        for req in data_model.data_requirements:
            reqs_by_slide.setdefault(req.slide_id, []).append(req)
    ev_by_id = {item.evidence_id: item for item in evidence_store.load_all()} if evidence_store else {}

    thin = Border(bottom=Side(style="thin", color="D5DBDF"))
    missing_fill = PatternFill("solid", fgColor="FFF4D6")

    content_rows_start = 2
    for page_num, card in enumerate(cards, start=1):
        if card.layout_type in STRUCTURAL_SLIDES:
            continue

        sheet_name = f"p{page_num} ({card.slide_id})"[:31]
        ws = wb.create_sheet(sheet_name)
        ws["A1"] = card.action_title
        ws["A1"].font = Font(name="Segoe UI", size=13, bold=True, color=primary)
        status_label = "illustrative_data_needed" if card.has_placeholders else "filled"
        ws["A2"] = f"Slide ID: {card.slide_id} | Status: {status_label} | Layout: {card.layout_type.value}"
        ws["A2"].font = Font(name="Segoe UI", size=10, color="64748B")
        ws.append([])
        ws.append(SLIDE_COLS)
        _style_header_row(ws, 4, len(SLIDE_COLS), primary)
        for i, w in enumerate(SLIDE_WIDTHS, start=1):
            ws.column_dimensions[get_column_letter(i)].width = w

        # Gather DataPoints associated with this slide
        slide_dps: list[DataPoint] = []
        seen_dp: set[str] = set()
        for did in card.data_point_ids:
            if did in dp_by_id and did not in seen_dp:
                slide_dps.append(dp_by_id[did])
                seen_dp.add(did)
        if data_model:
            for dp in data_model.data_points:
                if dp.used_in == card.slide_id and dp.dp_id not in seen_dp:
                    slide_dps.append(dp)
                    seen_dp.add(dp.dp_id)

        sourced_count = 0
        missing_count = 0

        for dp in slide_dps:
            ev = ev_by_id.get(dp.evidence_id) if dp.evidence_id else None
            src_name = dp.source_name or (Path(ev.source_file).name if ev else "")
            src_type = dp.source_type or (ev.source_type if ev else "")
            excerpt = dp.excerpt or (ev.content[:240] if ev else "")
            locator = dp.locator or (ev.location if ev else "")

            grade, check_note = _grade_datapoint(dp)
            is_missing = dp.placeholder or dp.value == "?"
            if is_missing:
                missing_count += 1
                val_out: object = "?"
            else:
                sourced_count += 1
                val_out = f"=Calculations!C{calc_rows[dp.dp_id]}" if dp.dp_id in calc_rows else dp.value

            calc_txt = dp.formula or ""
            if dp.derived_from:
                calc_txt = f"{calc_txt} (from {', '.join(dp.derived_from)})".strip()
            if dp.dp_id in calc_rows and (dp.calc or dp.derived_from):
                calc_txt = f"{calc_txt} -> live formula: Calculations!C{calc_rows[dp.dp_id]}".strip()

            ws.append(
                [
                    dp.label,
                    val_out,
                    dp.unit,
                    dp.period,
                    src_name,
                    src_type,
                    dp.source_tier.value if not is_missing else "",
                    grade,
                    dp.url,
                    excerpt,
                    locator,
                    dp.accessed,
                    dp.used_in or card.slide_id,
                    calc_txt,
                    check_note,
                ]
            )
            r = ws.max_row
            if dp.url:
                ws.cell(row=r, column=URL_COL).hyperlink = dp.url
            for col in range(1, len(SLIDE_COLS) + 1):
                cell = ws.cell(row=r, column=col)
                cell.alignment = Alignment(vertical="top", wrap_text=True)
                cell.border = thin
                if is_missing:
                    cell.fill = missing_fill
            if not is_missing and GRADE_FILL.get(grade):
                ws.cell(row=r, column=GRADE_COL).fill = PatternFill("solid", fgColor=GRADE_FILL[grade])

        # Fallback for v0.1 cards referencing EV-xxx directly without DataPoint entries
        if not slide_dps and card.evidence_ids:
            for ev_id in card.evidence_ids:
                ev = ev_by_id.get(ev_id)
                sourced_count += 1
                ws.append(
                    [
                        f"Evidence {ev_id}",
                        "Cited",
                        "",
                        "",
                        Path(ev.source_file).name if ev else ev_id,
                        ev.source_type if ev else "workspace",
                        "T2",
                        "A" if ev else "B",
                        "",
                        ev.content[:280] if ev else "",
                        ev.location if ev else "",
                        "",
                        card.slide_id,
                        "",
                        "Direct EV-xxx evidence citation",
                    ]
                )
                r = ws.max_row
                for col in range(1, len(SLIDE_COLS) + 1):
                    cell = ws.cell(row=r, column=col)
                    cell.alignment = Alignment(vertical="top", wrap_text=True)
                    cell.border = thin
                ws.cell(row=r, column=GRADE_COL).fill = PatternFill("solid", fgColor=GRADE_FILL["A"])

        # Open DataRequirements listed explicitly with amber MISSING (?) highlight
        for req in reqs_by_slide.get(card.slide_id, []):
            if req.status != "resolved":
                missing_count += 1
                ws.append(
                    [
                        req.description,
                        "MISSING (?)",
                        req.unit,
                        req.period,
                        "; ".join(req.candidate_sources),
                        "needed",
                        "",
                        "",
                        "",
                        "",
                        "",
                        "",
                        card.slide_id,
                        "",
                        f"Data needed ({req.req_id})",
                    ]
                )
                r = ws.max_row
                for col in range(1, len(SLIDE_COLS) + 1):
                    cell = ws.cell(row=r, column=col)
                    cell.alignment = Alignment(vertical="top", wrap_text=True)
                    cell.border = thin
                    cell.fill = missing_fill

        if card.has_placeholders and missing_count == 0:
            missing_count = 1
            ws.append(
                [
                    "Slide contains '?' placeholder figure",
                    "MISSING (?)",
                    "",
                    "",
                    "User / Research needed",
                    "needed",
                    "",
                    "",
                    "",
                    "",
                    "",
                    "",
                    card.slide_id,
                    "",
                    "Resolve at Checkpoint 3",
                ]
            )
            r = ws.max_row
            for col in range(1, len(SLIDE_COLS) + 1):
                ws.cell(row=r, column=col).fill = missing_fill

        idx_ws.append(
            [
                page_num,
                card.slide_id,
                card.action_title,
                "ILLUSTRATIVE (?)" if missing_count > 0 else "FILLED",
                sourced_count,
                missing_count,
                sheet_name,
            ]
        )
        ir = idx_ws.max_row
        idx_ws.cell(row=ir, column=7).hyperlink = f"#'{sheet_name}'!A1"
        idx_ws.cell(row=ir, column=7).font = Font(name="Segoe UI", color="0284C7", underline="single")
        if missing_count > 0:
            idx_ws.cell(row=ir, column=4).fill = missing_fill

    last_row = idx_ws.max_row
    if last_row >= content_rows_start:
        idx_ws.append(
            [
                "",
                "TOTAL",
                f"{last_row - 1} content slides audited",
                "",
                f"=SUM(E{content_rows_start}:E{last_row})",
                f"=SUM(F{content_rows_start}:F{last_row})",
                "",
            ]
        )
        tr = idx_ws.max_row
        for col in range(1, len(idx_headers) + 1):
            idx_ws.cell(row=tr, column=col).font = Font(name="Segoe UI", bold=True, color=primary)

    out = Path(output_path).resolve()
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out))
    return out
