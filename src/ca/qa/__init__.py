"""OOXML package validation, Layer-1 geometry audit, and Layer-2 PNG/Contact Sheet rendering."""

from ca.qa.geometry_audit import audit_pptx_geometry
from ca.qa.ooxml_validator import validate_ooxml_package
from ca.qa.preview_renderer import build_contact_sheet, render_previews

__all__ = [
    "audit_pptx_geometry",
    "build_contact_sheet",
    "render_previews",
    "validate_ooxml_package",
]
