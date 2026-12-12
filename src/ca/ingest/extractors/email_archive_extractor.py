"""Email (.eml/.msg) and archive (.zip/.7z) extractor using Kreuzberg and stdlib email parser."""

from __future__ import annotations

import email
import shutil
import tempfile
import zipfile
from email import policy
from email.message import EmailMessage
from pathlib import Path
from typing import Callable

import kreuzberg

from ca.ingest.evidence_store import EvidenceItem


def _extract_eml_clean(
    file_path: Path,
    assets_dir: Path | None,
    recurse_fn: Callable[[Path], list[EvidenceItem]] | None = None,
) -> list[EvidenceItem]:
    """Parse .eml headers, decoded plain text body, and attachments cleanly with zero MIME leakage."""
    raw_bytes = file_path.read_bytes()
    msg = email.message_from_bytes(raw_bytes, policy=policy.default)
    subject = str(msg.get("Subject", "(No Subject)"))
    sender = str(msg.get("From", ""))
    recipients = str(msg.get("To", ""))
    date_hdr = str(msg.get("Date", ""))

    body_parts: list[str] = []
    attachment_items: list[EvidenceItem] = []

    if isinstance(msg, EmailMessage):
        plain = msg.get_body(preferencelist=("plain", "html"))
        if plain is not None:
            content = plain.get_content()
            if isinstance(content, str):
                body_parts.append(content.strip())
        for part in msg.iter_attachments():
            filename = part.get_filename() or "attachment.bin"
            payload = part.get_payload(decode=True)
            if payload is None:
                continue
            target_dir = (assets_dir or file_path.parent) / "email_attachments"
            target_dir.mkdir(parents=True, exist_ok=True)
            att_path = target_dir / filename
            att_path.write_bytes(payload)
            if recurse_fn is not None:
                attachment_items.extend(recurse_fn(att_path))
            else:
                attachment_items.append(
                    EvidenceItem(
                        evidence_id="PENDING",
                        source_file=str(file_path),
                        source_type="email",
                        location=f"Email '{subject}' Attachment: {filename}",
                        content=f"Extracted email attachment saved at {att_path}",
                        asset_paths=[str(att_path)],
                    )
                )

    header_block = (
        f"Subject: {subject}\n"
        f"From: {sender}\n"
        f"To: {recipients}\n"
        f"Date: {date_hdr}"
    )
    full_text = header_block + ("\n\n" + "\n\n".join(body_parts) if body_parts else "")
    items = [
        EvidenceItem(
            evidence_id="PENDING",
            source_file=str(file_path),
            source_type="email",
            location=f"Email {date_hdr} | {subject}".strip(),
            content=full_text.strip(),
        )
    ]
    items.extend(attachment_items)
    return items


def extract_email_or_archive(
    file_path: Path,
    assets_dir: Path | None = None,
    recurse_fn: Callable[[Path], list[EvidenceItem]] | None = None,
) -> list[EvidenceItem]:
    """Extract .eml, .msg, .zip, and .7z using Kreuzberg + structured header/archive handling."""
    suffix = file_path.suffix.lower()

    if suffix == ".eml":
        return _extract_eml_clean(file_path, assets_dir, recurse_fn=recurse_fn)

    if suffix == ".zip" and recurse_fn is not None:
        items: list[EvidenceItem] = []
        extract_root = Path(tempfile.mkdtemp(prefix="ca_zip_"))
        try:
            with zipfile.ZipFile(file_path, "r") as zf:
                zf.extractall(extract_root)
            for inner in sorted(extract_root.rglob("*")):
                if inner.is_file():
                    items.extend(recurse_fn(inner))
        finally:
            shutil.rmtree(extract_root, ignore_errors=True)
        return items

    # .msg, .7z, or fallback via Kreuzberg
    config = kreuzberg.ExtractionConfig(extract_images=False)
    result = kreuzberg.extract_file_sync(file_path, config=config)
    content = (result.content or "").strip()
    meta_parts: list[str] = []
    if getattr(result, "metadata", None):
        for k in ("subject", "from", "to", "date", "title"):
            val = result.metadata.get(k) if isinstance(result.metadata, dict) else getattr(result.metadata, k, None)
            if val:
                meta_parts.append(f"{k.title()}: {val}")

    combined = ("\n".join(meta_parts) + "\n\n" + content).strip()
    if not combined:
        return []
    return [
        EvidenceItem(
            evidence_id="PENDING",
            source_file=str(file_path),
            source_type="email" if suffix in {".eml", ".msg"} else "archive",
            location=f"{file_path.name}",
            content=combined,
        )
    ]
