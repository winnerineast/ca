"""Seven firm-neutral executive presentation themes (colors and Latin typography)."""

from __future__ import annotations

from dataclasses import dataclass

from ca.render.ooxml_utils import ConsultingPalette, hex_to_rgb


@dataclass(frozen=True)
class ThemeSpec:
    """Complete palette and Latin font pairing for a presentation theme."""

    name: str
    display_name: str
    description: str
    primary_hex: str
    accent_hex: str
    palette: ConsultingPalette
    major_font: str = "Segoe UI"
    minor_font: str = "Segoe UI"


THEMES: dict[str, ThemeSpec] = {
    "navy": ThemeSpec(
        name="navy",
        display_name="Executive Navy",
        description="Deep navy with crisp sky-blue accent (default consulting standard)",
        primary_hex="#0B2545",
        accent_hex="#0284C7",
        palette=ConsultingPalette(
            navy=hex_to_rgb("#0B2545"),
            slate=hex_to_rgb("#334155"),
            muted=hex_to_rgb("#64748B"),
            accent_blue=hex_to_rgb("#0284C7"),
            positive_teal=hex_to_rgb("#0F766E"),
            alert_coral=hex_to_rgb("#B91C1C"),
            amber=hex_to_rgb("#D97706"),
            card_bg=hex_to_rgb("#F1F5F9"),
            zebra_bg=hex_to_rgb("#F8FAFC"),
            border=hex_to_rgb("#CBD5E1"),
        ),
        major_font="Segoe UI",
        minor_font="Segoe UI",
    ),
    "crimson": ThemeSpec(
        name="crimson",
        display_name="Executive Crimson",
        description="Charcoal slate paired with decisive crimson accent",
        primary_hex="#1E293B",
        accent_hex="#B91C1C",
        palette=ConsultingPalette(
            navy=hex_to_rgb("#1E293B"),
            slate=hex_to_rgb("#334155"),
            muted=hex_to_rgb("#64748B"),
            accent_blue=hex_to_rgb("#B91C1C"),
            positive_teal=hex_to_rgb("#15803D"),
            alert_coral=hex_to_rgb("#991B1B"),
            amber=hex_to_rgb("#D97706"),
            card_bg=hex_to_rgb("#F8FAFC"),
            zebra_bg=hex_to_rgb("#F1F5F9"),
            border=hex_to_rgb("#CBD5E1"),
        ),
        major_font="Georgia",
        minor_font="Arial",
    ),
    "forest": ThemeSpec(
        name="forest",
        display_name="Deep Forest",
        description="Deep forest green with warm gold-amber contrast",
        primary_hex="#143D2B",
        accent_hex="#15803D",
        palette=ConsultingPalette(
            navy=hex_to_rgb("#143D2B"),
            slate=hex_to_rgb("#273B33"),
            muted=hex_to_rgb("#5B7065"),
            accent_blue=hex_to_rgb("#15803D"),
            positive_teal=hex_to_rgb("#0F766E"),
            alert_coral=hex_to_rgb("#B91C1C"),
            amber=hex_to_rgb("#B45309"),
            card_bg=hex_to_rgb("#F2F7F4"),
            zebra_bg=hex_to_rgb("#F8FBF9"),
            border=hex_to_rgb("#C6D8CE"),
        ),
        major_font="Segoe UI",
        minor_font="Segoe UI",
    ),
    "mono": ThemeSpec(
        name="mono",
        display_name="Monochrome Print",
        description="High-contrast black, graphite, and cool gray built for crisp printing",
        primary_hex="#111827",
        accent_hex="#4B5563",
        palette=ConsultingPalette(
            navy=hex_to_rgb("#111827"),
            slate=hex_to_rgb("#374151"),
            muted=hex_to_rgb("#6B7280"),
            accent_blue=hex_to_rgb("#4B5563"),
            positive_teal=hex_to_rgb("#1F2937"),
            alert_coral=hex_to_rgb("#991B1B"),
            amber=hex_to_rgb("#6B7280"),
            card_bg=hex_to_rgb("#F3F4F6"),
            zebra_bg=hex_to_rgb("#F9FAFB"),
            border=hex_to_rgb("#D1D5DB"),
        ),
        major_font="Arial",
        minor_font="Arial",
    ),
    "vivid": ThemeSpec(
        name="vivid",
        display_name="Venture Vivid",
        description="Deep indigo paired with violet and coral for modern pitch decks",
        primary_hex="#1E1B4B",
        accent_hex="#6D28D9",
        palette=ConsultingPalette(
            navy=hex_to_rgb("#1E1B4B"),
            slate=hex_to_rgb("#312E81"),
            muted=hex_to_rgb("#64748B"),
            accent_blue=hex_to_rgb("#6D28D9"),
            positive_teal=hex_to_rgb("#0D9488"),
            alert_coral=hex_to_rgb("#E11D48"),
            amber=hex_to_rgb("#EA580C"),
            card_bg=hex_to_rgb("#F5F3FF"),
            zebra_bg=hex_to_rgb("#FAF9FF"),
            border=hex_to_rgb("#DDD6FE"),
        ),
        major_font="Segoe UI",
        minor_font="Segoe UI",
    ),
    "slate": ThemeSpec(
        name="slate",
        display_name="Steel Slate",
        description="Steel blue-slate paired with warm amber accents",
        primary_hex="#1E3A5F",
        accent_hex="#D97706",
        palette=ConsultingPalette(
            navy=hex_to_rgb("#1E3A5F"),
            slate=hex_to_rgb("#334155"),
            muted=hex_to_rgb("#64748B"),
            accent_blue=hex_to_rgb("#0369A1"),
            positive_teal=hex_to_rgb("#0F766E"),
            alert_coral=hex_to_rgb("#B91C1C"),
            amber=hex_to_rgb("#D97706"),
            card_bg=hex_to_rgb("#F1F5F9"),
            zebra_bg=hex_to_rgb("#F8FAFC"),
            border=hex_to_rgb("#CBD5E1"),
        ),
        major_font="Segoe UI",
        minor_font="Segoe UI",
    ),
    "terracotta": ThemeSpec(
        name="terracotta",
        display_name="Warm Terracotta",
        description="Deep espresso slate paired with warm terracotta accent",
        primary_hex="#2D2424",
        accent_hex="#C2410C",
        palette=ConsultingPalette(
            navy=hex_to_rgb("#2D2424"),
            slate=hex_to_rgb("#44403C"),
            muted=hex_to_rgb("#78716C"),
            accent_blue=hex_to_rgb("#C2410C"),
            positive_teal=hex_to_rgb("#0F766E"),
            alert_coral=hex_to_rgb("#B91C1C"),
            amber=hex_to_rgb("#D97706"),
            card_bg=hex_to_rgb("#FAF5F2"),
            zebra_bg=hex_to_rgb("#FDFBF9"),
            border=hex_to_rgb("#E7D8D0"),
        ),
        major_font="Georgia",
        minor_font="Segoe UI",
    ),
}


def get_theme(name: str | None) -> ThemeSpec:
    """Resolve a theme name cleanly, defaulting to Executive Navy."""
    if not name:
        return THEMES["navy"]
    key = name.strip().lower()
    return THEMES.get(key, THEMES["navy"])
