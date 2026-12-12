"""Tests for format-routed multi-source ingestion and BM25 EV-xxx evidence store."""

from __future__ import annotations

from email.message import EmailMessage
from pathlib import Path

import docx
import openpyxl
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Inches

from ca.ingest import BM25EvidenceStore, ingest_paths


def _create_sample_pptx(path: Path) -> None:
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[5])
    slide.shapes.title.text = "Q3 Enterprise Margin Performance"
    notes = slide.notes_slide.notes_text_frame
    notes.text = "CONFIDENTIAL NOTE: Gross margin dropped 420 bps due to unbilled API burst traffic."

    chart_data = CategoryChartData()
    chart_data.categories = ["Q1", "Q2", "Q3"]
    chart_data.add_series("Gross Margin %", (72.0, 70.5, 67.8))
    slide.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED,
        Inches(1),
        Inches(2),
        Inches(6),
        Inches(4),
        chart_data,
    )
    prs.save(str(path))


def _create_sample_eml(path: Path) -> None:
    msg = EmailMessage()
    msg["Subject"] = "Re: Enterprise Tier Overage Pricing"
    msg["From"] = "cfo@acme-corp.example"
    msg["To"] = "strategy@acme-corp.example"
    msg["Date"] = "Mon, 12 Oct 2026 09:30:00 +0000"
    msg.set_content(
        "Team,\n\nPlease verify that top 15% enterprise accounts consume 68% of API compute.\n"
        "Target migration window is Q1 2027.\n"
    )
    path.write_bytes(msg.as_bytes())


def _create_sample_docx(path: Path) -> None:
    doc = docx.Document()
    doc.add_heading("Commercial Transformation Memo", level=1)
    doc.add_paragraph("Hybrid pricing eliminates unmonetized compute overages.")
    tbl = doc.add_table(rows=2, cols=2)
    tbl.cell(0, 0).text = "Tier"
    tbl.cell(0, 1).text = "Annual Price"
    tbl.cell(1, 0).text = "Enterprise"
    tbl.cell(1, 1).text = "$120,000"
    doc.save(str(path))


def _create_sample_xlsx(path: Path) -> None:
    wb = openpyxl.Workbook()
    ws1 = wb.active
    ws1.title = "P&L Summary"
    ws1.append(["Metric", "FY25", "FY26E"])
    ws1.append(["Revenue ($M)", 42.0, 49.6])
    ws2 = wb.create_sheet("Cohort")
    ws2.append(["Segment", "NRR"])
    ws2.append(["Enterprise", "114%"])
    wb.save(str(path))


def _create_sample_md(path: Path) -> None:
    path.write_text(
        "# Go-To-Market Playbook\n\n"
        "## Segmentation\n"
        "Focus outbound motion on accounts >$50k ACV.\n\n"
        "### Channel Enablement\n"
        "Equip account executives with ROI calculator.\n",
        encoding="utf-8",
    )


def test_format_routed_ingestion_preserves_notes_charts_and_headers(tmp_path: Path) -> None:
    sources_dir = tmp_path / "inputs"
    sources_dir.mkdir()
    _create_sample_pptx(sources_dir / "prior_deck.pptx")
    _create_sample_eml(sources_dir / "cfo_note.eml")
    _create_sample_docx(sources_dir / "memo.docx")
    _create_sample_xlsx(sources_dir / "model.xlsx")
    _create_sample_md(sources_dir / "playbook.md")

    evidence_dir = tmp_path / "evidence"
    assets_dir = evidence_dir / "assets"
    store = BM25EvidenceStore(evidence_dir)

    summary = ingest_paths(store, [sources_dir], assets_dir=assets_dir)
    assert len(summary.files_processed) == 5
    assert summary.files_skipped == []
    assert summary.total_evidence_items >= 7

    all_items = store.load_all()
    assert all_items[0].evidence_id == "EV-001"

    # PPTX speaker notes and chart data preserved
    pptx_contents = "\n".join(i.content for i in all_items if i.source_type == "pptx")
    assert "420 bps" in pptx_contents
    assert "67.8" in pptx_contents
    assert any(i.source_type == "pptx" and "Speaker Notes" in i.location for i in all_items)

    # EML clean headers and zero raw MIME leakage
    eml_items = [i for i in all_items if i.source_type == "email"]
    assert len(eml_items) == 1
    assert "cfo@acme-corp.example" in eml_items[0].content
    assert "68% of API compute" in eml_items[0].content
    assert "Content-Transfer-Encoding" not in eml_items[0].content

    # DOCX table preserved
    docx_contents = "\n".join(i.content for i in all_items if i.source_type == "docx")
    assert "$120,000" in docx_contents

    # XLSX multi-sheet preserved
    xlsx_items = [i for i in all_items if i.source_type == "xlsx"]
    assert len(xlsx_items) == 2
    assert any("P&L Summary" in i.location and "49.6" in i.content for i in xlsx_items)

    # Markdown H1/H2/H3 parent-child location preserved
    md_items = [i for i in all_items if i.source_type == "markdown"]
    assert any("H1: Go-To-Market Playbook > H2: Segmentation > H3: Channel Enablement" in i.location for i in md_items)

    # BM25 search retrieves speaker note accurately
    hits = store.search("unbilled API burst traffic 420 bps", top_k=3)
    assert hits
    assert "420 bps" in hits[0].content
