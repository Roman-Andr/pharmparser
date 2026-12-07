"""The window's display-free logic: two-click delete and Russian plurals."""

from __future__ import annotations

from collections.abc import Callable
from typing import Any

import pytest

from pharmparser.ui.entry import DELETE_CONFIRMATION_MS
from pharmparser.ui.widgets import ConfirmButton


def make_button() -> tuple[Any, dict[str, Any], list[str], list[bool]]:
    """A ConfirmButton with Tk's scheduling and painting replaced by recorders."""
    button: Any = ConfirmButton.__new__(ConfirmButton)
    timer: dict[str, Any] = {}
    cancelled: list[str] = []
    confirmed: list[bool] = []

    def after(delay: int, callback: Callable[[], None]) -> str:
        timer.update(delay=delay, callback=callback)
        return "delete-confirmation"

    button.after = after
    button.after_cancel = cancelled.append
    button.winfo_exists = lambda: True
    button.painted = {}
    button.configure = lambda **style: button.painted.update(style)
    button._idle_style = {"text": "✕"}
    button._armed_style = {"text": "Удалить?"}
    button._on_confirm = lambda: confirmed.append(True)
    button._timeout_ms = DELETE_CONFIRMATION_MS
    button.confirmation_id = None
    return button, timer, cancelled, confirmed


def test_first_click_arms_the_button_for_five_seconds() -> None:
    button, timer, _cancelled, confirmed = make_button()

    button.request()

    assert button.armed
    assert button.painted["text"] == "Удалить?"
    assert timer["delay"] == DELETE_CONFIRMATION_MS == 5_000
    assert confirmed == []


def test_an_expired_confirmation_disarms_without_deleting() -> None:
    button, timer, _cancelled, confirmed = make_button()
    button.request()

    timer["callback"]()

    assert not button.armed
    assert button.painted["text"] == "✕"
    assert confirmed == []


def test_a_second_click_confirms_and_cancels_the_timer() -> None:
    button, _timer, cancelled, confirmed = make_button()
    button.request()

    button.request()

    assert confirmed == [True]
    assert cancelled == ["delete-confirmation"]
    assert not button.armed
    assert button.painted["text"] == "✕"


@pytest.mark.parametrize(
    ("count", "word"),
    [(1, "аптека"), (2, "аптеки"), (4, "аптеки"), (5, "аптек"), (11, "аптек"), (12, "аптек"), (21, "аптека"), (22, "аптеки")],
)
def test_pharmacy_counts_agree_in_russian(count: int, word: str) -> None:
    from pharmparser.ui.app import pharmacies

    assert pharmacies(count) == f"{count} {word}"
