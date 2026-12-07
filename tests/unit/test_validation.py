"""The checks the form runs while the user types."""

from __future__ import annotations

import pytest

from pharmparser.config import PharmacyEntry
from pharmparser.config.validation import RowStatus, check_row, check_rows, rename_problem

URL = "https://tabletka.by/pharmacies/3563"


@pytest.mark.parametrize(
    ("name", "url", "status"),
    [
        ("", "", RowStatus.EMPTY),
        ("  ", " ", RowStatus.EMPTY),
        ("Аптека", "", RowStatus.INCOMPLETE),
        ("", URL, RowStatus.INCOMPLETE),
        ("Аптека", URL, RowStatus.READY),
        ("Аптека", "https://tabletka.by/pharmacies/gomelskoe-n195-3/", RowStatus.READY),
        ("Аптека", "https://tabletka.by/pharmacies/Bad_Slug", RowStatus.INVALID),
        ("", "https://tabletka.by/pharmacies/?", RowStatus.INVALID),
    ],
)
def test_a_row_is_classified_by_what_is_filled_in(name: str, url: str, status: RowStatus) -> None:
    assert check_row(name, url).status is status


@pytest.mark.parametrize(
    "url", [URL, "https://tabletka.by/pharmacies/slug-1/", "https://tabletka.by/pharmacies/Bad_Slug", "x y"]
)
def test_the_form_agrees_with_the_config_model(url: str) -> None:
    """A row the form passes must save; a row it flags must be one the model refuses."""
    try:
        PharmacyEntry(name="A", url=url)
    except ValueError:
        model_accepts = False
    else:
        model_accepts = True
    assert (check_row("A", url).status is RowStatus.READY) == model_accepts


def test_duplicate_names_are_flagged_on_every_copy() -> None:
    checks = check_rows([("A", URL), ("B", URL), ("A ", URL), ("A", "")])
    assert [check.status for check in checks] == [
        RowStatus.INVALID,
        RowStatus.READY,
        RowStatus.INVALID,
        RowStatus.INCOMPLETE,
    ]
    assert checks[0].blocks_saving
    assert "уже есть" in checks[0].message


def test_a_profile_rename_must_be_non_blank_and_unique() -> None:
    assert rename_problem("Новый", ["Основной"]) is None
    assert rename_problem("  ", ["Основной"]) is not None
    assert rename_problem("Основной ", ["Основной"]) is not None
