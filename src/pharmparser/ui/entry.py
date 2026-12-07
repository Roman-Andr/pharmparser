"""One pharmacy as a card: status, name, URL, and a delete that asks twice."""

from __future__ import annotations

from collections.abc import Callable
from typing import Any, Literal

from customtkinter import CTkFrame, CTkLabel

from ..config import PharmacyEntry
from ..config.validation import RowCheck, RowStatus
from . import theme
from .theme import Fonts
from .widgets import ConfirmButton, create_custom_entry

DELETE_CONFIRMATION_MS = 5_000

type RunState = Literal["pending", "done", "failed"]

_DOT = "●"


class Entry(CTkFrame):
    def __init__(
        self,
        parent: Any,
        fonts: Fonts,
        on_delete: Callable[[Entry], None],
        on_change: Callable[[], object],
        initial_text: str = "",
        initial_url: str = "",
    ) -> None:
        super().__init__(
            parent,
            fg_color=theme.SURFACE,
            border_color=theme.BORDER,
            border_width=1,
            corner_radius=theme.RADIUS,
        )
        self.on_delete = on_delete
        self.on_change = on_change
        self.check = RowCheck(RowStatus.EMPTY)
        self.run_state: RunState | None = None
        self._run_message = ""
        self._focused: set[Any] = set()

        self.grid_columnconfigure(1, weight=2, uniform="fields")
        self.grid_columnconfigure(2, weight=3, uniform="fields")

        self.status = CTkLabel(self, text=_DOT, width=18, text_color=theme.FAINT, font=fonts.small)
        self.status.grid(row=0, column=0, padx=(14, 4), pady=12)

        self.text = create_custom_entry(self, "Название аптеки", initial_text, fonts)
        self.text.grid(row=0, column=1, padx=(4, 6), pady=12, sticky="ew")
        self.url = create_custom_entry(self, "https://tabletka.by/pharmacies/…", initial_url, fonts)
        self.url.grid(row=0, column=2, padx=(6, 6), pady=12, sticky="ew")

        self.delete_button = ConfirmButton(
            self,
            text="✕",
            armed_text="Удалить?",
            command=lambda: self.on_delete(self),
            timeout_ms=DELETE_CONFIRMATION_MS,
            width=36,
            height=36,
            corner_radius=theme.RADIUS_SMALL,
            font=fonts.body_bold,
        )
        self.delete_button.grid(row=0, column=3, padx=(6, 12), pady=12)

        self.hint = CTkLabel(self, text="", anchor="w", justify="left", font=fonts.small, height=16)
        self.hint.bind("<Configure>", lambda event: self.hint.configure(wraplength=max(200, event.width - 8)))

        for field in (self.text, self.url):
            field.bind("<KeyRelease>", lambda _event: self._edited(), add="+")
            field.bind("<<Paste>>", lambda _event: self.after_idle(self._edited), add="+")
            field.bind("<FocusIn>", lambda _event, f=field: self._set_focus(f, True), add="+")
            field.bind("<FocusOut>", lambda _event, f=field: self._set_focus(f, False), add="+")

    def _edited(self) -> None:
        """An edit makes the last run's mark on this row stale."""
        if self.run_state is not None:
            self.set_run_state(None)
        self.on_change()

    # -- values ------------------------------------------------------------------

    def get_text(self) -> str:
        return self.text.get()

    def get_url(self) -> str:
        return self.url.get()

    def to_config(self) -> PharmacyEntry:
        return PharmacyEntry(name=self.get_text().strip(), url=self.get_url().strip())

    def focus_name(self) -> None:
        self.text.focus_set()

    def request_delete(self) -> None:
        self.delete_button.request()

    @property
    def delete_confirmation_id(self) -> str | None:
        return self.delete_button.confirmation_id

    def reset_delete_confirmation(self) -> None:
        self.delete_button.disarm()

    # -- appearance --------------------------------------------------------------

    def set_check(self, check: RowCheck) -> None:
        """Show what validation thinks of the row. A run's outcome takes priority."""
        if check == self.check:
            return
        self.check = check
        self._render()

    def set_run_state(self, state: RunState | None, message: str = "") -> None:
        self.run_state = state
        self._run_message = message
        self._render()

    def set_locked(self, locked: bool) -> None:
        state = "disabled" if locked else "normal"
        for widget in (self.text, self.url, self.delete_button):
            widget.configure(state=state)

    def _set_focus(self, field: Any, focused: bool) -> None:
        if focused:
            self._focused.add(field)
        else:
            self._focused.discard(field)
        self._render()

    def _render(self) -> None:
        invalid = self.check.status is RowStatus.INVALID
        dot_colour = {
            RowStatus.EMPTY: theme.FAINT,
            RowStatus.INCOMPLETE: theme.WARNING,
            RowStatus.INVALID: theme.DANGER,
            RowStatus.READY: theme.SUCCESS,
        }[self.check.status]
        dot, hint, hint_colour = _DOT, self.check.message, theme.MUTED if not invalid else theme.DANGER

        match self.run_state:
            case "pending":
                dot, dot_colour = "…", theme.ACCENT
            case "done":
                dot, dot_colour = "✓", theme.SUCCESS
            case "failed":
                dot, dot_colour = "✕", theme.DANGER
                hint, hint_colour = self._run_message, theme.DANGER

        self.status.configure(text=dot, text_color=dot_colour)
        self.configure(border_color=theme.DANGER if invalid or self.run_state == "failed" else theme.BORDER)
        for field in (self.text, self.url):
            if field in self._focused:
                colour = theme.ACCENT
            elif invalid:
                colour = theme.DANGER
            else:
                colour = theme.BORDER
            field.configure(border_color=colour)

        if hint:
            self.hint.configure(text=hint, text_color=hint_colour)
            self.hint.grid(row=1, column=1, columnspan=2, padx=(6, 6), pady=(0, 12), sticky="ew")
        else:
            self.hint.grid_remove()
