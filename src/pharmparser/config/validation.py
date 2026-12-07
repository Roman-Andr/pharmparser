"""Checks the window runs on every keystroke, phrased for the user.

The rules are the config model's own — a row's URL must end with a pharmacy id
or slug, pharmacy names in a profile must be distinct, profile names must be
distinct — restated as plain functions over strings so the form can flag a row
while it is being typed, instead of the whole save failing with a pydantic
traceback when the window closes. Pure: no I/O, no toolkit.
"""

from __future__ import annotations

from collections import Counter
from collections.abc import Iterable, Sequence
from dataclasses import dataclass
from enum import StrEnum

from .models import PHARMACY_KEY


class RowStatus(StrEnum):
    EMPTY = "empty"
    """Nothing typed yet. Legal, and skipped when parsing."""
    INCOMPLETE = "incomplete"
    """Only one of the two fields is filled. Legal to save, skipped when parsing."""
    INVALID = "invalid"
    """Cannot be saved or parsed as it stands."""
    READY = "ready"


@dataclass(frozen=True, slots=True)
class RowCheck:
    status: RowStatus
    message: str = ""

    @property
    def blocks_saving(self) -> bool:
        return self.status is RowStatus.INVALID


def pharmacy_key(url: str) -> str:
    """The last path segment of a pharmacy URL — what ``PharmacyEntry`` keys on."""
    return url.strip().rstrip("/").rsplit("/", 1)[-1]


def check_row(name: str, url: str) -> RowCheck:
    """One row on its own, without regard to its neighbours."""
    name, url = name.strip(), url.strip()
    if url and not PHARMACY_KEY.fullmatch(pharmacy_key(url)):
        return RowCheck(RowStatus.INVALID, "Ссылка должна заканчиваться номером или адресом аптеки")
    if not name and not url:
        return RowCheck(RowStatus.EMPTY)
    if not url:
        return RowCheck(RowStatus.INCOMPLETE, "Добавьте ссылку на аптеку")
    if not name:
        return RowCheck(RowStatus.INCOMPLETE, "Добавьте название — оно станет заголовком столбца")
    return RowCheck(RowStatus.READY)


def check_rows(rows: Sequence[tuple[str, str]]) -> list[RowCheck]:
    """Every row of a profile, including the rule that spans rows: unique names."""
    checks = [check_row(name, url) for name, url in rows]
    ready = [name.strip() for (name, _), check in zip(rows, checks, strict=True) if check.status is RowStatus.READY]
    names = Counter(ready)
    return [
        RowCheck(RowStatus.INVALID, "Такое название уже есть в профиле")
        if check.status is RowStatus.READY and names[name.strip()] > 1
        else check
        for (name, _), check in zip(rows, checks, strict=True)
    ]


def rename_problem(new_name: str, other_names: Iterable[str]) -> str | None:
    """Why a profile cannot take ``new_name``, or ``None`` if it can."""
    name = new_name.strip()
    if not name:
        return "Название профиля не может быть пустым"
    if name in {other.strip() for other in other_names}:
        return f"Профиль «{name}» уже есть"
    return None
