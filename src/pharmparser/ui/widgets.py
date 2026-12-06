"""Small widget factories.

Lived in ``utils/`` until phase 5, where its re-export meant ``import utils``
pulled in the whole GUI toolkit — so ``core.parser_engine`` transitively depended
on customtkinter (A3).
"""

from __future__ import annotations

from tkinter import Event
from typing import Any, Literal

from customtkinter import CTkEntry


def _select_all(event: Event[Any]) -> Literal["break"]:
    """Select the whole field and stop Tk's default Ctrl+A (go to line start)."""
    event.widget.select_range(0, "end")
    event.widget.icursor("end")
    return "break"


def _clear_selection(event: Event[Any]) -> None:
    event.widget.select_clear()


def create_custom_entry(parent: Any, placeholder: str, initial_text: str = "") -> CTkEntry:
    """A text entry with select-all and clear-selection bound the usual way."""
    entry = CTkEntry(parent, placeholder_text=placeholder)
    if initial_text:
        entry.insert(0, initial_text)
    entry.bind("<Control-a>", _select_all)
    entry.bind("<Escape>", _clear_selection)
    return entry
