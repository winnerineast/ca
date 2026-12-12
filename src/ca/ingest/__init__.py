"""Format-routed multi-source ingestion and EV-xxx evidence store."""

from ca.ingest.evidence_store import BM25EvidenceStore, EvidenceIndex, EvidenceItem
from ca.ingest.router import IngestSummary, ingest_paths

__all__ = [
    "BM25EvidenceStore",
    "EvidenceIndex",
    "EvidenceItem",
    "IngestSummary",
    "ingest_paths",
]
