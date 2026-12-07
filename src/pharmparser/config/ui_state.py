"""What the window remembers between runs that is not part of the report setup.

Kept out of ``config.json`` on purpose: that file is the user's hand-edited
pharmacy list and report settings, its on-disk shape is a compatibility promise,
and a theme toggle has no business rewriting it. This file is disposable — if it
is missing or unreadable the window simply starts with the defaults.
"""

from __future__ import annotations

import json
import logging
from pathlib import Path
from typing import Any, Literal

from pydantic import BaseModel, ConfigDict, ValidationError, field_validator

logger = logging.getLogger(__name__)

UI_STATE_FILE_NAME = ".pharmparser-ui.json"

type Appearance = Literal["light", "dark"]


class UiState(BaseModel):
    model_config = ConfigDict(extra="ignore")

    @field_validator("appearance", mode="before")
    @classmethod
    def _unknown_appearance_is_dark(cls, value: Any) -> Any:
        return value if value in ("light", "dark") else "dark"

    appearance: Appearance = "dark"
    """Dark unless the user picks light; an unknown value falls back to dark."""
    use_cache: bool = False
    last_profile: str | None = None


def ui_state_path(config_file: Path) -> Path:
    """Beside ``config.json``, so each config folder keeps its own preferences."""
    return config_file.parent / UI_STATE_FILE_NAME


def load_ui_state(path: Path) -> UiState:
    try:
        return UiState.model_validate_json(path.read_text(encoding="utf-8"))
    except FileNotFoundError:
        return UiState()
    except (OSError, ValueError, ValidationError):
        logger.warning("Ignoring unreadable UI state at %s", path, exc_info=True)
        return UiState()


def save_ui_state(state: UiState, path: Path) -> None:
    try:
        path.write_text(json.dumps(state.model_dump(), ensure_ascii=False, indent=2), encoding="utf-8")
    except OSError:
        logger.warning("Could not save UI state to %s", path, exc_info=True)
