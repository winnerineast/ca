"""Document (.docx/.pdf/.rtf) extractor using OpenDocKit with optional Docling upgrade."""

from __future__ import annotations

import zipfile
from pathlib import Path

import docx
import opendockit

from ca.ingest.evidence_store import EvidenceItem


def _extract_docx_images(file_path: Path, assets_dir: Path | None) -> list[str]:
    if assets_dir is None or file_path.suffix.lower() != ".docx":
        return []
    saved: list[str] = []
    try:
        with zipfile.ZipFile(file_path, "r") as zf:
            for name in sorted(zf.namelist()):
                if name.startswith("word/media/") and not name.endswith("/"):
                    assets_dir.mkdir(parents=True, exist_ok=True)
                    out_name = f"{file_path.stem}_{Path(name).name}"
                    out_path = assets_dir / out_name
                    out_path.write_bytes(zf.read(name))
                    saved.append(str(out_path))
    except Exception:
        pass
    return saved


def _extract_docx_tables_fallback(file_path: Path) -> list[list[list[str]]]:
    """Ensure merged or complex tables in .docx are captured structurally."""
    tables: list[list[list[str]]] = []
    try:
        doc = docx.Document(str(file_path))
        for tbl in doc.tables:
            rows = [[cell.text.strip() for cell in row.cells] for row in tbl.rows]
            if rows:
                tables.append(rows)
    except Exception:
        pass
    return tables


def _try_docling_pdf(file_path: Path) -> list[EvidenceItem] | None:
    """Use optional ca[docling] for dense multi-column/scanned PDFs if installed."""
    try:
        from docling.document_converter import DocumentConverter  # type: ignore[import-not-found]
    except ImportError:
        return None

    try:
        converter = DocumentConverter()
        conv = converter.convert(str(file_path))
        md = conv.document.export_to_markdown()
        if md and md.strip():
            return [
                EvidenceItem(
                    evidence_id="PENDING",
                    source_file=str(file_path),
                    source_type="pdf",
                    location="Full Document (Docling)",
                    content=md.strip(),
                )
            ]
    except Exception:
        return None
    return None


def extract_document(file_path: Path, assets_dir: Path | None = None) -> list[EvidenceItem]:
    """Extract .docx, .doc, .pdf, or .rtf via OpenDocKit with asset preservation."""
    suffix = file_path.suffix.lower()
    source_type = "pdf" if suffix == ".pdf" else "docx"
    saved_assets = _extract_docx_images(file_path, assets_dir)

    items: list[EvidenceItem] = []
    raw_bytes = file_path.read_bytes()
    opts = opendockit.ConvertOptions(
        include_footnotes=True,
        include_headers_footers=True,
        extract_images=bool(assets_dir is not None and suffix == ".pdf"),
    )
    res = opendockit.convert(raw_bytes, filename=file_path.name, options=opts)

    if suffix == ".pdf" and len((res.text or "").strip()) < 80:
        docling_items = _try_docling_pdf(file_path)
        if docling_items:
            return docling_items

    if getattr(res, "images", None) and assets_dir is not None:
        assets_dir.mkdir(parents=True, exist_ok=True)
        for idx, img in enumerate(res.images, start=1):
            data = getattr(img, "data", None)
            ext = getattr(img, "ext", "png") or "png"
            if isinstance(data, (bytes, bytearray)):
                out = assets_dir / f"{file_path.stem}_img_{idx}.{ext.lstrip('.')}"
                out.write_bytes(bytes(data))
                saved_assets.append(str(out))

    if res.sections:
        for idx, sec in enumerate(res.sections, start=1):
            txt = (sec.text or "").strip()
            if not txt:
                continue
            loc = sec.title.strip() if sec.title else f"{'Page' if suffix == '.pdf' else 'Section'} {idx}"
            items.append(
                EvidenceItem(
                    evidence_id="PENDING",
                    source_file=str(file_path),
                    source_type=source_type,
                    location=loc,
                    content=txt,
                    asset_paths=saved_assets if idx == 1 else [],
                )
            )
    elif (res.text or "").strip():
        items.append(
            EvidenceItem(
                evidence_id="PENDING",
                source_file=str(file_path),
                source_type=source_type,
                location="Document Body",
                content=res.text.strip(),
                asset_paths=saved_assets,
            )
        )

    if suffix == ".docx":
        for t_idx, rows in enumerate(_extract_docx_tables_fallback(file_path), start=1):
            items.append(
                EvidenceItem(
                    evidence_id="PENDING",
                    source_file=str(file_path),
                    source_type="docx",
                    location=f"Table {t_idx}",
                    content="\n".join(" | ".join(r) for r in rows),
                    structured_table=rows,
                )
            )

    return items
