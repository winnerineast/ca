"""Provenance-backed EV-xxx evidence store with BM25 retrieval and ACL hooks."""

from __future__ import annotations

import json
import math
import re
from collections import Counter
from pathlib import Path
from typing import Any, Protocol

from pydantic import BaseModel, Field

TOKEN_RE = re.compile(r"[a-z0-9]+(?:\.[0-9]+)?")


def _tokenize(text: str) -> list[str]:
    return TOKEN_RE.findall(text.lower())


class EvidenceItem(BaseModel):
    """Single provenance-tracked unit extracted from client or research materials."""

    evidence_id: str = Field(min_length=1)
    source_file: str
    source_type: str
    location: str
    content: str
    structured_table: list[list[str]] | None = None
    asset_paths: list[str] = Field(default_factory=list)
    acl_tags: list[str] = Field(default_factory=lambda: ["local_workspace"])


class EvidenceIndex(Protocol):
    """Abstract retrieval interface allowing LightRAG or vector backends in v0.3."""

    def add_items(self, items: list[EvidenceItem]) -> list[EvidenceItem]: ...

    def search(
        self,
        query: str,
        top_k: int = 8,
        source_type: str | None = None,
        source_file: str | None = None,
        acl_tags: list[str] | None = None,
    ) -> list[EvidenceItem]: ...

    def get_by_ids(self, evidence_ids: list[str]) -> list[EvidenceItem]: ...


class BM25EvidenceStore:
    """JSONL-backed EV-xxx evidence repository with pure-Python BM25 search."""

    def __init__(self, evidence_dir: str | Path) -> None:
        self.evidence_dir = Path(evidence_dir)
        self.evidence_dir.mkdir(parents=True, exist_ok=True)
        self.jsonl_path = self.evidence_dir / "evidence.jsonl"

    def load_all(self) -> list[EvidenceItem]:
        """Load all persisted EvidenceItem records in insertion order."""
        if not self.jsonl_path.exists():
            return []
        items: list[EvidenceItem] = []
        for line in self.jsonl_path.read_text(encoding="utf-8").splitlines():
            line = line.strip()
            if line:
                items.append(EvidenceItem.model_validate_json(line))
        return items

    def _next_index(self, existing: list[EvidenceItem]) -> int:
        max_id = 0
        for item in existing:
            match = re.match(r"^EV-(\d+)$", item.evidence_id)
            if match:
                max_id = max(max_id, int(match.group(1)))
        return max_id + 1

    def add_items(self, items: list[EvidenceItem]) -> list[EvidenceItem]:
        """Assign sequential EV-xxx IDs and append items to evidence.jsonl."""
        existing = self.load_all()
        next_num = self._next_index(existing)
        assigned: list[EvidenceItem] = []
        with self.jsonl_path.open("a", encoding="utf-8") as fh:
            for item in items:
                if not item.evidence_id or item.evidence_id == "PENDING":
                    item.evidence_id = f"EV-{next_num:03d}"
                    next_num += 1
                fh.write(json.dumps(item.model_dump(mode="json")) + "\n")
                assigned.append(item)
        return assigned

    def get_by_ids(self, evidence_ids: list[str]) -> list[EvidenceItem]:
        """Retrieve exact EvidenceItem records by EV-xxx ID."""
        wanted = set(evidence_ids)
        return [item for item in self.load_all() if item.evidence_id in wanted]

    def search(
        self,
        query: str,
        top_k: int = 8,
        source_type: str | None = None,
        source_file: str | None = None,
        acl_tags: list[str] | None = None,
    ) -> list[EvidenceItem]:
        """Rank matching evidence items using Okapi BM25 with metadata/ACL filters."""
        candidates = self.load_all()
        if source_type:
            candidates = [c for c in candidates if c.source_type == source_type]
        if source_file:
            needle = source_file.lower()
            candidates = [c for c in candidates if needle in c.source_file.lower()]
        if acl_tags:
            allowed = set(acl_tags)
            candidates = [c for c in candidates if set(c.acl_tags) & allowed]

        if not candidates:
            return []

        q_tokens = _tokenize(query)
        if not q_tokens:
            return candidates[:top_k]

        docs: list[list[str]] = []
        for item in candidates:
            table_txt = ""
            if item.structured_table:
                table_txt = " ".join(" ".join(row) for row in item.structured_table)
            docs.append(_tokenize(f"{item.location} {item.content} {table_txt}"))

        n_docs = len(docs)
        avgdl = sum(len(d) for d in docs) / max(1, n_docs)
        doc_freqs: Counter[str] = Counter()
        for doc in docs:
            doc_freqs.update(set(doc))

        k1 = 1.5
        b = 0.75
        scored: list[tuple[float, EvidenceItem]] = []
        for item, doc in zip(candidates, docs):
            if not doc:
                continue
            tf_counts = Counter(doc)
            dl = len(doc)
            score = 0.0
            for qt in q_tokens:
                df = doc_freqs.get(qt, 0)
                if df == 0:
                    continue
                idf = math.log(1.0 + (n_docs - df + 0.5) / (df + 0.5))
                tf = tf_counts[qt]
                denom = tf + k1 * (1.0 - b + b * (dl / max(1.0, avgdl)))
                score += idf * ((tf * (k1 + 1.0)) / denom)
            if score > 0.0:
                scored.append((score, item))

        scored.sort(key=lambda pair: pair[0], reverse=True)
        if not scored:
            return candidates[:top_k]
        return [item for _, item in scored[:top_k]]

    def stats(self) -> dict[str, Any]:
        """Return count summary grouped by source_type."""
        counts: Counter[str] = Counter()
        all_items = self.load_all()
        for item in all_items:
            counts[item.source_type] += 1
        return {"total": len(all_items), "by_type": dict(counts)}
