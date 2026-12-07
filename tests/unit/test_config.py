"""Tests for the pydantic configuration schema and loader."""

import json
from pathlib import Path
from typing import Any

import pytest
from pydantic import HttpUrl, ValidationError

from pharmparser.config import AppConfig, ConfigError, ExportSettings, PharmacyEntry, Profile, RequestConfig
from pharmparser.config.env import EnvOverrides
from pharmparser.config.loader import load_config, save_config

RAW: dict[str, Any] = {
    "profiles": {
        "Мой профиль": {
            "Аптека 1": "https://tabletka.by/pharmacies/111",
            "Аптека 2": "https://tabletka.by/pharmacies/222",
        }
    },
    "settings": {
        "green": "19CF1F",
        "red": "E81737",
        "title": "Тест",
        "fileName": "data.xlsx",
        "colWidth": 50,
        "cellWidth": 15,
        "diffWidth": 10,
    },
    "request": {
        "url": "https://tabletka.by/api/drug-availability/drugs-by-pharmacy/",
        "headers": {},
    },
}

LEGACY_REQUEST: dict[str, Any] = {
    "url": "https://tabletka.by/ajax-request/reload-pharmacy-price",
    "headers": {
        "Cookie": "PHPSESSID=abc; lim-result=5000",
        "Content-Type": "application/x-www-form-urlencoded; charset=UTF-8",
        "host": "tabletka.by",
    },
    "data": {"sort": "name", "_csrf": "token"},
}
"""A ``request`` section written for the pre-2026 site."""


def write(tmp_path: Path, raw: dict[str, Any]) -> Path:
    path = tmp_path / "config.json"
    path.write_text(json.dumps(raw, ensure_ascii=False), encoding="utf-8")
    return path


# -- schema -------------------------------------------------------------------


def test_disk_mapping_becomes_named_profiles() -> None:
    config = AppConfig.model_validate(RAW)
    (profile,) = config.profiles
    assert profile.name == "Мой профиль"
    assert [entry.name for entry in profile.pharmacies] == ["Аптека 1", "Аптека 2"]
    assert [entry.pharmacy_id for entry in profile.pharmacies] == ["111", "222"]


def test_camel_case_settings_are_read_into_snake_case() -> None:
    settings = AppConfig.model_validate(RAW).settings
    assert settings.file_name == "data.xlsx"
    assert settings.col_width == 50
    assert settings.macro_file_name == "data.xlsm"


def test_settings_fall_back_to_defaults() -> None:
    config = AppConfig.model_validate({**RAW, "settings": {}})
    assert config.settings == ExportSettings()


def test_colours_accept_a_leading_hash() -> None:
    assert ExportSettings.model_validate({"green": "#19CF1F"}).green == "19CF1F"


def test_invalid_colour_is_rejected() -> None:
    with pytest.raises(ValidationError, match="green"):
        ExportSettings.model_validate({"green": "not-a-colour"})


def test_non_positive_widths_are_rejected() -> None:
    with pytest.raises(ValidationError):
        ExportSettings.model_validate({"colWidth": 0})


def test_unknown_settings_key_is_reported() -> None:
    with pytest.raises(ValidationError, match="colWith"):
        ExportSettings.model_validate({"colWith": 10})


@pytest.mark.parametrize(
    ("url", "key"),
    [
        ("https://tabletka.by/pharmacies/3563", "3563"),
        ("https://tabletka.by/pharmacies/3563/", "3563"),
        ("https://tabletka.by/pharmacies/gomelskoe-up-farmaciya-apteka-n195-3/", "gomelskoe-up-farmaciya-apteka-n195-3"),
    ],
)
def test_a_pharmacy_url_may_end_with_an_id_or_a_slug(url: str, key: str) -> None:
    """Since the 2026 redesign the site links pharmacies by slug rather than id."""
    assert PharmacyEntry(name="A", url=url).pharmacy_id == key


@pytest.mark.parametrize("url", ["https://tabletka.by/pharmacies/Аптека", "https://tabletka.by/pharmacies/a b", "/"])
def test_a_pharmacy_url_without_an_id_or_slug_is_rejected(url: str) -> None:
    with pytest.raises(ValidationError, match="id or slug"):
        PharmacyEntry(name="A", url=url)


def test_blank_rows_are_allowed_but_not_scrapable() -> None:
    """The UI creates an empty row whenever "Add" is pressed."""
    profile = Profile(name="P", pharmacies=[PharmacyEntry(), PharmacyEntry(name="A", url="https://x.by/1")])
    assert len(profile.pharmacies) == 2
    assert [entry.name for entry in profile.scrapable] == ["A"]


def test_duplicate_pharmacy_names_in_a_profile_are_rejected() -> None:
    """B14: names label report columns, so they must be distinguishable."""
    with pytest.raises(ValidationError, match="duplicate pharmacy names"):
        Profile(
            name="P",
            pharmacies=[
                PharmacyEntry(name="Аптека", url="https://tabletka.by/pharmacies/1"),
                PharmacyEntry(name="Аптека", url="https://tabletka.by/pharmacies/2"),
            ],
        )


def test_the_request_section_is_optional() -> None:
    """The price API needs no session, so there is nothing a user must fill in."""
    config = AppConfig.model_validate({"profiles": RAW["profiles"]})
    assert config.request == RequestConfig()
    assert config.request.endpoint == "https://tabletka.by/api/drug-availability/drugs-by-pharmacy/"


def test_a_legacy_request_section_is_migrated_to_the_new_api() -> None:
    """Pre-2026 configs name the old HTML endpoint and carry a session.

    None of it applies to the JSON API — the form Content-Type would break it — so
    the whole section falls back to the defaults.
    """
    config = AppConfig.model_validate({**RAW, "request": LEGACY_REQUEST})
    assert config.request == RequestConfig()


def test_a_migrated_config_saves_without_the_stale_credentials(tmp_path: Path) -> None:
    path = write(tmp_path, {**RAW, "request": LEGACY_REQUEST})
    save_config(load_config(path), path)
    saved = json.loads(path.read_text(encoding="utf-8"))
    assert saved["request"] == RAW["request"]
    assert "PHPSESSID" not in path.read_text(encoding="utf-8")


def test_a_legacy_section_keeps_a_custom_url() -> None:
    """How a test or a mirror points the client elsewhere survives the migration."""
    legacy = {**LEGACY_REQUEST, "url": "http://127.0.0.1:8080/api/drug-availability/drugs-by-pharmacy/"}
    config = AppConfig.model_validate({**RAW, "request": legacy})
    assert str(config.request.url) == legacy["url"]
    assert config.request.headers == {}


def test_the_origin_and_lookup_url_derive_from_the_api_url() -> None:
    request = RequestConfig(url=HttpUrl("http://127.0.0.1:8080/api/drug-availability/drugs-by-pharmacy/"))
    assert request.origin == "http://127.0.0.1:8080"
    assert request.pharmacy_lookup_url("some-slug") == "http://127.0.0.1:8080/api/pharmacy/display/some-slug"
    assert RequestConfig().origin == "https://tabletka.by"


# -- round trip ---------------------------------------------------------------


def test_serialisation_preserves_the_on_disk_shape() -> None:
    assert AppConfig.model_validate(RAW).model_dump() == RAW


def test_profile_names_survive_a_round_trip(tmp_path: Path) -> None:
    """A6: names used to be regenerated as "Profile 1..N" on every save."""
    path = write(tmp_path, RAW)
    save_config(load_config(path), path)
    assert list(json.loads(path.read_text(encoding="utf-8"))["profiles"]) == ["Мой профиль"]


def test_save_is_atomic(tmp_path: Path) -> None:
    path = write(tmp_path, RAW)
    save_config(load_config(path), path)
    # No stray temporary files left behind.
    assert [p.name for p in tmp_path.iterdir()] == ["config.json"]


# -- loader errors -------------------------------------------------------------


def test_missing_config_gives_an_actionable_message(tmp_path: Path) -> None:
    with pytest.raises(ConfigError, match=r"config\.json\.example"):
        load_config(tmp_path / "config.json")


def test_malformed_json_is_reported_as_such(tmp_path: Path) -> None:
    path = tmp_path / "config.json"
    path.write_text("{oh no", encoding="utf-8")
    with pytest.raises(ConfigError, match="not valid JSON"):
        load_config(path)


def test_validation_errors_name_the_offending_field(tmp_path: Path) -> None:
    broken = {**RAW, "settings": {**RAW["settings"], "colWidth": -5}}
    with pytest.raises(ConfigError, match=r"settings\.colWidth"):
        load_config(write(tmp_path, broken))


# -- environment overrides -----------------------------------------------------


def test_env_overrides_replace_the_file_name(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setenv("PHARMPARSER_FILE_NAME", "report.xlsx")
    assert load_config(write(tmp_path, RAW)).settings.file_name == "report.xlsx"


def test_the_retired_session_overrides_are_ignored(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    """``PHARMPARSER_COOKIE``/``_CSRF`` fed the pre-2026 session; a stale one must not break loading."""
    monkeypatch.setenv("PHARMPARSER_COOKIE", "PHPSESSID=from-env")
    monkeypatch.setenv("PHARMPARSER_CSRF", "fresh")
    assert load_config(write(tmp_path, RAW)).request == RequestConfig()


def test_absent_env_leaves_the_file_untouched() -> None:
    config = AppConfig.model_validate(RAW)
    assert EnvOverrides(file_name=None).apply(config) == config


# -- settings.title (B15) ------------------------------------------------------


def test_title_defaults_to_the_analysis_sheet_name() -> None:
    assert ExportSettings().title == "Анализ"


def test_title_is_stripped() -> None:
    assert ExportSettings(title="  Сводка  ").title == "Сводка"


@pytest.mark.parametrize(
    ("title", "reason"),
    [
        ("", "cannot be blank"),
        ("   ", "cannot be blank"),
        ("Отчёт по аптекам за прошлый календарный месяц", "31 characters"),
        ("Отчёт/сводка", "Excel forbids it"),
        ("Данные", "already a sheet"),
        ("Проценты", "already a sheet"),
    ],
)
def test_unusable_titles_are_rejected_with_an_actionable_message(title: str, reason: str) -> None:
    """It names a worksheet now, so Excel's rules apply — and are explained."""
    with pytest.raises(ValidationError) as error:
        ExportSettings(title=title)
    assert reason in str(error.value)
