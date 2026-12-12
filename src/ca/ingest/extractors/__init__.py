"""Format-specific document, email, presentation, tabular, and markdown extractors."""

from ca.ingest.extractors.document_extractor import extract_document
from ca.ingest.extractors.email_archive_extractor import extract_email_or_archive
from ca.ingest.extractors.markdown_extractor import extract_markdown
from ca.ingest.extractors.pptx_extractor import extract_pptx
from ca.ingest.extractors.tabular_extractor import extract_tabular

__all__ = [
    "extract_document",
    "extract_email_or_archive",
    "extract_markdown",
    "extract_pptx",
    "extract_tabular",
]
