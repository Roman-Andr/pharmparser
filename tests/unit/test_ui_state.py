from __future__ import annotations

from pathlib import Path

from pharmparser.config.ui_state import UiState, load_ui_state, save_ui_state, ui_state_path


def test_the_state_round_trips(tmp_path: Path) -> None:
    path = ui_state_path(tmp_path / "config.json")
    state = UiState(appearance="dark", use_cache=True, last_profile="Основной")
    save_ui_state(state, path)
    assert load_ui_state(path) == state


def test_a_missing_or_broken_file_means_the_defaults(tmp_path: Path) -> None:
    path = tmp_path / "state.json"
    assert load_ui_state(path) == UiState()
    path.write_text("{not json", encoding="utf-8")
    assert load_ui_state(path) == UiState()
    path.write_text('{"appearance": "neon", "use_cache": true}', encoding="utf-8")
    assert load_ui_state(path) == UiState(use_cache=True)


def test_the_window_is_dark_unless_told_otherwise() -> None:
    assert UiState().appearance == "dark"
    assert UiState.model_validate({"appearance": "system"}).appearance == "dark"
    assert UiState.model_validate({"appearance": "light"}).appearance == "light"
