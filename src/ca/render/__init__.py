"""Native OOXML rendering, template inspection, and atomic JSON Patch engine."""

from ca.render.ooxml_builder import render_deck
from ca.render.patcher import apply_slide_patches
from ca.render.template_inspector import TemplateProfile, inspect_template
from ca.render.themes import THEMES, ThemeSpec, get_theme

__all__ = [
    "THEMES",
    "TemplateProfile",
    "ThemeSpec",
    "apply_slide_patches",
    "get_theme",
    "inspect_template",
    "render_deck",
]
