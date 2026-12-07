"""Small styled building blocks shared by the window's parts.

Lived in ``utils/`` until phase 5, where its re-export meant ``import utils``
pulled in the whole GUI toolkit — so ``core.parser_engine`` transitively depended
on customtkinter (A3).
"""

from __future__ import annotations

from collections.abc import Callable
from tkinter import Event
from typing import Any, Literal

from customtkinter import CTkButton, CTkEntry, CTkFrame, CTkLabel

from . import theme
from .theme import Fonts

type ToastKind = Literal["info", "success", "error"]

TOAST_MS = 4_500
"""How long an info or success toast stays up. Errors stay until dismissed."""
SLIDE_MS = 180
FRAME_MS = 15
SLIDE_DISTANCE = 28


def _select_all(event: Event[Any]) -> Literal["break"]:
    """Select the whole field and stop Tk's default Ctrl+A (go to line start)."""
    event.widget.select_range(0, "end")
    event.widget.icursor("end")
    return "break"


def _clear_selection(event: Event[Any]) -> None:
    event.widget.select_clear()


def create_custom_entry(
    parent: Any, placeholder: str, initial_text: str = "", fonts: Fonts | None = None, **style: Any
) -> CTkEntry:
    """A text field in the app's style, with select-all and clear-selection bound."""
    options: dict[str, Any] = {
        "placeholder_text": placeholder,
        "height": 36,
        "corner_radius": theme.RADIUS_SMALL,
        "border_width": 1,
        "fg_color": theme.FIELD,
        "border_color": theme.BORDER,
        "text_color": theme.TEXT,
        "placeholder_text_color": theme.FAINT,
    }
    if fonts is not None:
        options["font"] = fonts.body
    entry = CTkEntry(parent, **(options | style))
    if initial_text:
        entry.insert(0, initial_text)
    entry.bind("<Control-a>", _select_all)
    entry.bind("<Escape>", _clear_selection, add="+")
    return entry


def ease_out(t: float) -> float:
    return 1 - (1 - t) ** 3


class Toaster:
    """One toast at a time in the window's bottom-right corner, sliding in.

    Toasts replace modal message boxes for anything the user need not answer:
    they do not steal focus or block the window, and the work that raised them
    can carry on underneath.
    """

    def __init__(self, root: Any, fonts: Fonts, bottom_offset: int = 0) -> None:
        self.root = root
        self.fonts = fonts
        self.bottom_offset = bottom_offset
        self.current: CTkFrame | None = None
        self.message: str | None = None
        self._jobs: list[str] = []

    def show(
        self,
        message: str,
        kind: ToastKind = "info",
        *,
        action: tuple[str, Callable[[], None]] | None = None,
    ) -> None:
        self.dismiss()
        self.message = message

        accent = {"info": theme.ACCENT, "success": theme.SUCCESS, "error": theme.DANGER}[kind]
        icon = {"info": "i", "success": "✓", "error": "!"}[kind]

        toast = CTkFrame(
            self.root,
            fg_color=theme.SURFACE,
            border_color=theme.BORDER_STRONG,
            border_width=1,
            corner_radius=theme.RADIUS,
        )
        toast.grid_columnconfigure(1, weight=1)
        CTkLabel(
            toast,
            text=icon,
            width=24,
            height=24,
            corner_radius=12,
            fg_color=accent,
            text_color=theme.ON_ACCENT,
            font=self.fonts.body_bold,
        ).grid(row=0, column=0, padx=(14, 10), pady=14, sticky="n")
        CTkLabel(
            toast,
            text=message,
            justify="left",
            anchor="w",
            wraplength=340,
            text_color=theme.TEXT,
            font=self.fonts.body,
        ).grid(row=0, column=1, pady=14, sticky="w")

        column = 2
        if action is not None:
            label, command = action

            def run_action() -> None:
                self.dismiss()
                command()

            CTkButton(
                toast,
                text=label,
                width=0,
                height=30,
                corner_radius=theme.RADIUS_SMALL,
                fg_color=theme.ACCENT_TINT,
                hover_color=theme.SURFACE_HOVER,
                text_color=theme.ACCENT,
                font=self.fonts.button,
                command=run_action,
            ).grid(row=0, column=column, padx=(12, 0), pady=12, sticky="n")
            column += 1

        CTkButton(
            toast,
            text="✕",
            width=28,
            height=28,
            corner_radius=theme.RADIUS_SMALL,
            fg_color="transparent",
            hover_color=theme.SURFACE_HOVER,
            text_color=theme.MUTED,
            font=self.fonts.body,
            command=self.dismiss,
        ).grid(row=0, column=column, padx=(6, 10), pady=12, sticky="n")

        self.current = toast
        toast.lift()
        self._slide(toast, 0)
        if kind != "error":
            self._jobs.append(self.root.after(TOAST_MS, self.dismiss))

    def _place(self, toast: CTkFrame, progress: float) -> None:
        offset = round(SLIDE_DISTANCE * (1 - ease_out(progress)))
        toast.place(relx=1.0, rely=1.0, x=-theme.PAD, y=-(theme.PAD + self.bottom_offset) + offset, anchor="se")

    def _slide(self, toast: CTkFrame, elapsed: int) -> None:
        if self.current is not toast:
            return
        self._place(toast, min(1.0, elapsed / SLIDE_MS))
        if elapsed < SLIDE_MS:
            self._jobs.append(self.root.after(FRAME_MS, self._slide, toast, elapsed + FRAME_MS))

    def dismiss(self) -> None:
        for job in self._jobs:
            self.root.after_cancel(job)
        self._jobs.clear()
        if self.current is not None:
            self.current.destroy()
        self.current = None
        self.message = None


class ConfirmButton(CTkButton):
    """A destructive button that asks "sure?" in place, instead of a dialog.

    The first click arms it for ``timeout_ms``; a second click within that window
    runs ``command``. Letting the timer run out disarms it.
    """

    def __init__(
        self,
        parent: Any,
        *,
        text: str,
        armed_text: str,
        command: Callable[[], None],
        timeout_ms: int,
        **style: Any,
    ) -> None:
        self._idle_style = {
            "text": text,
            "fg_color": style.pop("fg_color", "transparent"),
            "hover_color": style.pop("hover_color", theme.DANGER_TINT),
            "text_color": style.pop("text_color", theme.MUTED),
        }
        self._armed_style = {
            "text": armed_text,
            "fg_color": theme.DANGER,
            "hover_color": theme.DANGER_HOVER,
            "text_color": theme.ON_ACCENT,
        }
        self._on_confirm = command
        self._timeout_ms = timeout_ms
        self.confirmation_id: str | None = None
        super().__init__(parent, command=self.request, **self._idle_style, **style)

    @property
    def armed(self) -> bool:
        return self.confirmation_id is not None

    def request(self) -> None:
        if self.confirmation_id is None:
            self.configure(**self._armed_style)
            self.confirmation_id = self.after(self._timeout_ms, self.disarm)
            return
        self.after_cancel(self.confirmation_id)
        self.confirmation_id = None
        self.configure(**self._idle_style)
        self._on_confirm()

    def disarm(self) -> None:
        if self.confirmation_id is not None:
            self.after_cancel(self.confirmation_id)
        self.confirmation_id = None
        if self.winfo_exists():
            self.configure(**self._idle_style)

    def destroy(self) -> None:
        if self.confirmation_id is not None:
            self.after_cancel(self.confirmation_id)
            self.confirmation_id = None
        super().destroy()
