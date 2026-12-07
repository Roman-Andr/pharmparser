"""Design tokens: every colour, radius and type size the window uses.

Colours are ``(light, dark)`` pairs, which CustomTkinter resolves against the
current appearance mode itself — switching theme repaints without rebuilding a
single widget. Nothing outside this module should spell a hex value.
"""

from __future__ import annotations

import sys
import tkinter.font
from dataclasses import dataclass
from typing import Any

from customtkinter import CTkFont

type Colour = tuple[str, str]

# Surfaces, from the window background up.
BG: Colour = ("#F3F5F7", "#0F1215")
SIDEBAR: Colour = ("#FAFBFC", "#14181C")
SURFACE: Colour = ("#FFFFFF", "#1A1F24")
SURFACE_HOVER: Colour = ("#F0F3F5", "#222830")
FIELD: Colour = ("#F6F8FA", "#12161A")
BORDER: Colour = ("#E2E6EA", "#262D35")
BORDER_STRONG: Colour = ("#CDD3D9", "#36404A")

# Text.
TEXT: Colour = ("#12171C", "#E9EDF1")
MUTED: Colour = ("#66717C", "#8A96A2")
FAINT: Colour = ("#9AA4AE", "#5C6772")

# Accent: a pharmacy green-teal, and its quiet tint for selected rows.
ACCENT: Colour = ("#0C8F7E", "#26B39F")
ACCENT_HOVER: Colour = ("#0A7769", "#1F9887")
ACCENT_TINT: Colour = ("#E3F4F1", "#16302C")
ON_ACCENT: Colour = ("#FFFFFF", "#06110F")

# Status.
SUCCESS: Colour = ("#1C9A55", "#3FC983")
WARNING: Colour = ("#B7791F", "#E0A946")
DANGER: Colour = ("#D2394A", "#F0606E")
DANGER_HOVER: Colour = ("#B42F3E", "#D84F5C")
DANGER_TINT: Colour = ("#FBE9EB", "#3A1E22")

RADIUS = 10
RADIUS_SMALL = 8
PAD = 24
"""Outer gutter of the main column."""
GAP = 12

SIDEBAR_WIDTH = 248


def _family() -> str:
    """The platform's own UI face, so the window reads as native, not as Tk."""
    preferred = {
        "win32": ("Segoe UI Variable Text", "Segoe UI"),
        "darwin": ("SF Pro Text", "Helvetica Neue"),
    }.get(sys.platform, ("Inter", "Cantarell", "Ubuntu", "Noto Sans", "DejaVu Sans"))
    available = set(tkinter.font.families())
    return next((family for family in preferred if family in available), "TkDefaultFont")


@dataclass(frozen=True, slots=True)
class Fonts:
    """Created once the root window exists — Tk fonts cannot outlive or precede it."""

    title: CTkFont
    heading: CTkFont
    body: CTkFont
    body_bold: CTkFont
    small: CTkFont
    caption: CTkFont
    button: CTkFont

    @classmethod
    def create(cls) -> Fonts:
        family = _family()

        def make(size: int, weight: Any = "normal") -> CTkFont:
            return CTkFont(family=family, size=size, weight=weight)

        return cls(
            title=make(22, "bold"),
            heading=make(15, "bold"),
            body=make(13),
            body_bold=make(13, "bold"),
            small=make(12),
            caption=make(11, "bold"),
            button=make(13, "bold"),
        )
