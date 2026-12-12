"""Deterministic extension-based ingestion router."""

from __future__ import annotations

from pathlib import Path

from pydantic import BaseModel, Field

from ca.ingest.evidence_store import BM25EvidenceStore, EvidenceItem
from ca.ingest.extractors import (
    extract_document,
    extract_email_or_archive,
    extract_markdown,
    extract_pptx,
    extract_tabular,
)

SUPPORTED_EXTENSIONS: frozenset[str] = frozenset(
    {
        ".pptx",
        ".ppt",
        ".eml",
        ".msg",
        ".zip",
        ".7z",
        ".docx",
        ".doc",
        ".pdf",
        ".rtf",
        ".xlsx",
        ".csv",
        ".md",
        ".markdown",
        ".txt",
    }
)


class IngestSummary(BaseModel):
    """Summary returned by ca_ingest."""

    files_processed: list[str] = Field(default_factory=list)
    files_skipped: list[str] = Field(default_factory=list)
    items_added: int = 0
    total_evidence_items: int = 0
    by_type: dict[str, int] = Field(default_factory=dict)
    asset_paths: list[str] = Field(default_factory=list)
    sample_evidence_ids: list[str] = Field(default_factory=list)


def _extract_single_file(file_path: Path, assets_dir: Path | None) -> list[EvidenceItem]:
    ext = file_path.suffix.lower()
    if ext in {".pptx", ".ppt"}:
        return extract_pptx(file_path, assets_dir=assets_dir)
    if ext in {".eml", ".msg", ".zip", ".7z"}:
        return extract_email_or_archive(
            file_path,
            assets_dir=assets_dir,
            recurse_fn=lambda p: _extract_single_file(p, assets_dir),
        )
    if ext in {".docx", ".doc", ".pdf", ".rtf"}:
        return extract_document(file_path, assets_dir=assets_dir)
    if ext in {".xlsx", ".csv"}:
        return extract_tabular(file_path)
    if ext in {".md", ".markdown", ".txt"}:
        return extract_markdown(file_path)
    return []


def ingest_paths(
    store: BM25EvidenceStore,
    paths: list[str | Path],
    assets_dir: Path | None = None,
) -> IngestSummary:
    """Walk files/directories, route by extension, and append EV-xxx items into store."""
    resolved_files: list[Path] = []
    skipped: list[str] = []

    for raw in paths:
        p = Path(raw).resolve()
        if not p.exists():
            skipped.append(f"{raw} (not found)")
            continue
        if p.is_dir():
            for child in sorted(p.rglob("*")):
                if child.is_file() and child.suffix.lower() in SUPPORTED_EXTENSIONS:
                    resolved_files.append(child)
        elif p.is_file():
            if p.suffix.lower() in SUPPORTED_EXTENSIONS:
                resolved_files.append(p)
            else:
                skipped.append(f"{p} (unsupported extension '{p.suffix}')")

    extracted_items: list[EvidenceItem] = []
    processed: list[str] = []
    assets: list[str] = []

    for file_path in resolved_files:
        items = _extract_single_file(file_path, assets_dir=assets_dir)
        if items:
            processed.append(str(file_path))
            extracted_items.extend(items)
            for item in items:
                assets.extend(item.asset_paths)
        else:
            skipped.append(f"{file_path} (empty extraction)")

    assigned = store.add_items(extracted_items) if extracted_items else []
    stats = store.stats()

    return IngestSummary(
        files_processed=processed,
        files_skipped=skipped,
        items_added=len(assigned),
        total_evidence_items=stats["total"],
        by_type=stats["by_type"],
        asset_paths=sorted(set(assets)),
        sample_evidence_ids=[i.evidence_id for i in assigned[:10]],
    )
