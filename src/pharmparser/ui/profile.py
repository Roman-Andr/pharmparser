"""One profile's pharmacy list: the cards, an empty state, and an add button.

Cards are built the first time a profile is shown, not at startup, so a config
with many large profiles opens as fast as one with a single small one.
"""

from __future__ import annotations

from collections.abc import Callable
from dataclasses import dataclass
from typing import Any

from customtkinter import CTkButton, CTkFrame, CTkLabel

from ..config import Profile as ProfileConfig
from ..config.validation import RowStatus, check_rows
from . import theme
from .entry import Entry
from .theme import Fonts


@dataclass(frozen=True, slots=True)
class Summary:
    total: int
    ready: int
    invalid: int


class Profile:
    """The widgets for one profile's pharmacy list."""

    def __init__(
        self,
        parent: Any,
        config: ProfileConfig,
        fonts: Fonts,
        on_change: Callable[[], None] = lambda: None,
    ) -> None:
        self.parent = parent
        self.name = config.name
        self.fonts = fonts
        self.on_change = on_change
        self._config = config
        self._entries: list[Entry] | None = None
        self.container: CTkFrame | None = None
        self._empty: CTkFrame | None = None
        self._add_button: CTkButton | None = None

    # -- building ----------------------------------------------------------------

    @property
    def entries(self) -> list[Entry]:
        if self._entries is None:
            self._build()
        assert self._entries is not None
        return self._entries

    def _build(self) -> None:
        self.container = CTkFrame(self.parent, fg_color="transparent")
        self._add_button = CTkButton(
            self.container,
            text="+   Добавить аптеку",
            height=44,
            corner_radius=theme.RADIUS,
            border_width=1,
            border_color=theme.BORDER_STRONG,
            fg_color="transparent",
            hover_color=theme.SURFACE_HOVER,
            text_color=theme.MUTED,
            font=self.fonts.button,
            command=self.add_entry,
        )
        self._add_button.pack(fill="x", pady=(2, 8))
        self._empty = self._build_empty_state()
        self._entries = []
        for entry in self._config.pharmacies:
            self._append(entry.name, entry.url)
        self._refresh()

    def _build_empty_state(self) -> CTkFrame:
        assert self.container is not None
        empty = CTkFrame(self.container, fg_color="transparent")
        CTkLabel(empty, text="В профиле пока нет аптек", font=self.fonts.heading, text_color=theme.TEXT).pack(
            pady=(56, 0)
        )
        CTkLabel(
            empty,
            text=(
                "Добавьте аптеки со ссылками на tabletka.by —\n"
                "первая станет эталоном, с которым сравниваются остальные."
            ),
            font=self.fonts.body,
            text_color=theme.MUTED,
            justify="center",
        ).pack(pady=(6, 20))
        return empty

    def _append(self, name: str = "", url: str = "") -> Entry:
        assert self._entries is not None and self.container is not None
        entry = Entry(
            self.container,
            self.fonts,
            on_delete=self.delete_entry,
            on_change=self.validate,
            initial_text=name,
            initial_url=url,
        )
        entry.pack(fill="x", pady=(0, 8), before=self._add_button)
        self._entries.append(entry)
        return entry

    # -- showing -----------------------------------------------------------------

    def display(self) -> None:
        self.entries  # noqa: B018 — build on first show
        assert self.container is not None
        self.container.pack(fill="x", expand=True, padx=(0, 6))

    def hide(self) -> None:
        if self.container is not None:
            self.container.pack_forget()

    def destroy(self) -> None:
        if self.container is not None:
            self.container.destroy()

    # -- editing -----------------------------------------------------------------

    def add_entry(self) -> Entry:
        entry = self._append()
        self._refresh()
        entry.focus_name()
        return entry

    def delete_entry(self, entry: Entry | None = None) -> None:
        if not self.entries:
            return
        target = entry or self.entries[-1]
        if target not in self.entries:
            return
        self.entries.remove(target)
        target.destroy()
        self._refresh()

    def set_locked(self, locked: bool) -> None:
        for entry in self.entries:
            entry.set_locked(locked)
        if self._add_button is not None:
            self._add_button.configure(state="disabled" if locked else "normal")

    def clear_run_state(self) -> None:
        for entry in self.entries:
            entry.set_run_state(None)

    # -- state -------------------------------------------------------------------

    def _refresh(self) -> None:
        if self._empty is not None:
            if self.entries:
                self._empty.pack_forget()
            else:
                self._empty.pack(fill="x", before=self._add_button)
        self.validate()

    def validate(self) -> Summary:
        """Re-check every row (duplicates span rows) and repaint the cards."""
        if self._entries is not None:
            checks = check_rows([(entry.get_text(), entry.get_url()) for entry in self._entries])
            for entry, check in zip(self._entries, checks, strict=True):
                entry.set_check(check)
        self.on_change()
        return self.summary

    @property
    def summary(self) -> Summary:
        if self._entries is None:
            checks = check_rows([(entry.name, entry.url) for entry in self._config.pharmacies])
        else:
            checks = [entry.check for entry in self._entries]
        return Summary(
            total=sum(check.status is not RowStatus.EMPTY for check in checks),
            ready=sum(check.status is RowStatus.READY for check in checks),
            invalid=sum(check.status is RowStatus.INVALID for check in checks),
        )

    def ready_entries(self) -> list[Entry]:
        return [entry for entry in self.entries if entry.check.status is RowStatus.READY]

    def to_config(self) -> ProfileConfig:
        """Snapshot the current widget contents back into a config model.

        Raises ``ValueError`` if a row is invalid; check :attr:`summary` first.
        """
        if self._entries is None:
            return self._config.model_copy(update={"name": self.name})
        return ProfileConfig(name=self.name, pharmacies=[entry.to_config() for entry in self._entries])
