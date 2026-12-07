"""The sidebar's list of profiles. Draws and reports clicks; the app decides.

Profiles are keyed by their own names, which survive a restart: they used to be
regenerated as "Profile 1..N" on every save (A6).
"""

from __future__ import annotations

from collections.abc import Callable, Sequence
from typing import Any

from customtkinter import CTkButton, CTkScrollableFrame

from . import theme
from .theme import Fonts


class ProfileSelector(CTkScrollableFrame):
    def __init__(self, parent: Any, fonts: Fonts, on_select: Callable[[str], None]) -> None:
        super().__init__(
            parent,
            fg_color="transparent",
            scrollbar_button_color=theme.BORDER,
            scrollbar_button_hover_color=theme.BORDER_STRONG,
        )
        self.fonts = fonts
        self.on_select = on_select
        self.buttons: dict[str, CTkButton] = {}
        self.selected: str | None = None
        self._order: list[str] = []
        self._button_texts: dict[str, str] = {}

    def render(self, items: Sequence[tuple[str, int]], selected: str | None) -> None:
        """Show ``(name, pharmacy count)`` rows, reusing buttons where it can.

        Runs on every keystroke (the counts change), so it only repacks when the
        list itself changed and only relabels a button whose text did.
        """
        names = [name for name, _ in items]
        if names == self._order:
            for name, count in items:
                self._relabel(name, count)
            if selected != self.selected:
                self.select(selected)
            return

        self._order = names
        for name in list(self.buttons):
            if name not in names:
                self.buttons.pop(name).destroy()
                self._button_texts.pop(name, None)
        for button in self.buttons.values():
            button.pack_forget()
        for name, count in items:
            button = self.buttons.get(name)
            if button is None:
                button = CTkButton(
                    self,
                    height=38,
                    anchor="w",
                    corner_radius=theme.RADIUS_SMALL,
                    font=self.fonts.body,
                    command=lambda name=name: self.on_select(name),
                )
                self.buttons[name] = button
            self._relabel(name, count)
            button.pack(fill="x", pady=1)
        self.select(selected)

    def _relabel(self, name: str, count: int) -> None:
        text = f"{name}   ·  {count}" if count else name
        if self._button_texts.get(name) != text:
            self._button_texts[name] = text
            self.buttons[name].configure(text=text)

    def select(self, name: str | None) -> None:
        self.selected = name
        for button_name, button in self.buttons.items():
            if button_name == name:
                button.configure(
                    fg_color=theme.ACCENT_TINT,
                    hover_color=theme.ACCENT_TINT,
                    text_color=theme.ACCENT,
                    font=self.fonts.body_bold,
                )
            else:
                button.configure(
                    fg_color="transparent",
                    hover_color=theme.SURFACE_HOVER,
                    text_color=theme.TEXT,
                    font=self.fonts.body,
                )
