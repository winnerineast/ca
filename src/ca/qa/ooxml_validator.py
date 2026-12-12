"""OOXML ZIP, XML, relationship, and chart integrity validator."""

from __future__ import annotations

import posixpath
import zipfile
from pathlib import Path

from lxml import etree

REQUIRED_PARTS = ("[Content_Types].xml", "_rels/.rels", "ppt/presentation.xml")


def _resolve_rel_target(rels_path: str, target: str) -> str:
    """Resolve an OOXML relative Target against the part owning the .rels file."""
    # e.g. ppt/slides/_rels/slide1.xml.rels -> owner dir is ppt/slides
    if rels_path == "_rels/.rels":
        base_dir = ""
    else:
        rels_dir = posixpath.dirname(rels_path)
        base_dir = posixpath.dirname(rels_dir) if rels_dir.endswith("_rels") else rels_dir
    if target.startswith("/"):
        return target.lstrip("/")
    return posixpath.normpath(posixpath.join(base_dir, target)).replace("\\", "/")


def validate_ooxml_package(pptx_path: str | Path) -> tuple[bool, list[str]]:
    """Validate ZIP readability, XML well-formedness, and internal relationship targets."""
    target = Path(pptx_path).resolve()
    errors: list[str] = []

    if not target.exists():
        return False, [f"PPTX file does not exist: {target}"]

    try:
        zf = zipfile.ZipFile(target, "r")
    except zipfile.BadZipFile as exc:
        return False, [f"Corrupted ZIP container: {exc}"]

    with zf:
        names = set(zf.namelist())
        for req in REQUIRED_PARTS:
            if req not in names:
                errors.append(f"Missing required OOXML part: {req}")

        # Parse all XML / .rels parts
        for name in sorted(names):
            if name.endswith(".xml") or name.endswith(".rels"):
                try:
                    raw = zf.read(name)
                    root = etree.fromstring(raw)
                except etree.XMLSyntaxError as exc:
                    errors.append(f"Malformed XML in {name}: {exc}")
                    continue

                if name.endswith(".rels"):
                    for rel in root:
                        mode = rel.get("TargetMode", "Internal")
                        rel_target = rel.get("Target", "")
                        if mode == "External" or not rel_target or rel_target == "NULL":
                            continue
                        resolved = _resolve_rel_target(name, rel_target)
                        if resolved not in names:
                            errors.append(f"Broken relationship in {name}: target '{rel_target}' -> '{resolved}' missing")

        # Validate presentation.xml can also be parsed cleanly
        if "ppt/presentation.xml" in names:
            try:
                pres_root = etree.fromstring(zf.read("ppt/presentation.xml"))
                sld_ids = pres_root.findall(".//{http://schemas.openxmlformats.org/presentationml/2006/main}sldId")
                if not sld_ids:
                    errors.append("ppt/presentation.xml contains zero slides.")
            except etree.XMLSyntaxError as exc:
                errors.append(f"Invalid ppt/presentation.xml: {exc}")

    return len(errors) == 0, errors
