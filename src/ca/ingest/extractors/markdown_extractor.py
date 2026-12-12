"""Markdown and plain text extractor using H1/H2/H3 parent-child chunking."""

from __future__ import annotations

import re
from pathlib import Path

from ca.ingest.evidence_store import EvidenceItem

HEADING_RE = re.compile(r"^(#{1,3})\s+(.+?)\s*$")


def extract_markdown(file_path: Path) -> list[EvidenceItem]:
    """Chunk .md/.txt files by H1/H2/H3 headers while retaining parent hierarchy context."""
    raw = file_path.read_text(encoding="utf-8", errors="replace")
    lines = raw.splitlines()

    if file_path.suffix.lower() == ".txt":
        cleaned = raw.strip()
        if not cleaned:
            return []
        return [
            EvidenceItem(
                evidence_id="PENDING",
                source_file=str(file_path),
                source_type="markdown",
                location=f"Text '{file_path.name}'",
                content=cleaned,
            )
        ]

    h1 = ""
    h2 = ""
    h3 = ""
    buffer: list[str] = []
    items: list[EvidenceItem] = []

    def _current_location() -> str:
        parts = []
        if h1:
            parts.append(f"H1: {h1}")
        if h2:
            parts.append(f"H2: {h2}")
        if h3:
            parts.append(f"H3: {h3}")
        return " > ".join(parts) if parts else f"Markdown '{file_path.name}'"

    def _flush() -> None:
        text = "\n".join(buffer).strip()
        if text:
            items.append(
                EvidenceItem(
                    evidence_id="PENDING",
                    source_file=str(file_path),
                    source_type="markdown",
                    location=_current_location(),
                    content=text,
                )
            )
        buffer.clear()

    in_code_fence = False
    for line in lines:
        if line.strip().startswith("```"):
            in_code_fence = not in_code_fence
            buffer.append(line)
            continue

        if not in_code_fence:
            match = HEADING_RE.match(line)
            if match:
                _flush()
                level = len(match.group(1))
                title = match.group(2).strip()
                if level == 1:
                    h1, h2, h3 = title, "", ""
                elif level == 2:
                    h2, h3 = title, ""
                else:
                    h3 = title
                continue

        buffer.append(line)

    _flush()
    return items
