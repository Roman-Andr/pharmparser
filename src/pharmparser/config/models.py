"""Validated configuration schema.

The on-disk format is preserved exactly as earlier versions wrote it — profiles as
a name -> {pharmacy name: url} mapping, and camelCase keys under ``settings`` — so
existing ``config.json`` files keep working. Internally everything is snake_case
and validated.
"""

from __future__ import annotations

import re
from typing import Annotated, Any

from pydantic import (
    BaseModel,
    ConfigDict,
    Field,
    HttpUrl,
    StringConstraints,
    field_validator,
    model_serializer,
    model_validator,
)
from pydantic.alias_generators import to_camel

HexColour = Annotated[str, StringConstraints(pattern=r"^[0-9A-Fa-f]{6}$")]
"""An RRGGBB colour, as openpyxl's PatternFill expects it."""

DATA_SHEET = "Данные"
PERCENT_SHEET = "Проценты"
"""The two fixed sheet names. Only the summary sheet is nameable, via ``title``."""

DEFAULT_ANALYSIS_SHEET = "Анализ"

DEFAULT_PRICE_API = "https://tabletka.by/api/drug-availability/drugs-by-pharmacy/"
"""The JSON price API the site's own pharmacy page calls since the 2026 redesign."""
LEGACY_PRICE_PATH = "/ajax-request/reload-pharmacy-price"
"""The pre-2026 HTML endpoint. Configs still naming it are migrated on load."""
PHARMACY_LOOKUP_PATH = "/api/pharmacy/display/"
"""Resolves a pharmacy slug (or id) to the pharmacy's details, numeric id included."""
PHARMACY_KEY = re.compile(r"[0-9a-z][0-9a-z-]*")
"""A pharmacy URL's last segment: a numeric id or a lowercase slug."""

ILLEGAL_SHEET_CHARACTERS = frozenset("[]:*?/\\")
"""Characters Excel refuses in a worksheet name."""
MAX_SHEET_NAME_LENGTH = 31
"""Excel's own limit on a worksheet name."""


class ExportSettings(BaseModel):
    """Appearance of the generated workbook."""

    model_config = ConfigDict(alias_generator=to_camel, populate_by_name=True, extra="forbid")

    green: HexColour = "19CF1F"
    """Fill for a competitor price above the reference."""
    red: HexColour = "E81737"
    """Fill for a competitor price below the reference."""
    title: str = DEFAULT_ANALYSIS_SHEET
    """Name of the summary sheet, and the workbook's document title.

    B15: this was loaded, validated and written back, but nothing ever read it.
    It now names the analysis sheet — which is what the default, and the value in
    real user configs, already spelled — so setting it has a visible effect
    instead of being silently discarded.
    """
    file_name: str = "data.xlsx"
    col_width: int = Field(default=50, gt=0)
    cell_width: int = Field(default=15, gt=0)
    diff_width: int = Field(default=10, gt=0)

    @field_validator("green", "red", mode="before")
    @classmethod
    def _strip_hash(cls, value: Any) -> Any:
        """Accept ``#RRGGBB`` as well as ``RRGGBB``."""
        return value[1:] if isinstance(value, str) and value.startswith("#") else value

    @field_validator("title")
    @classmethod
    def _must_be_a_usable_sheet_name(cls, value: str) -> str:
        """Reject titles Excel would refuse or that would collide with a fixed sheet."""
        title = value.strip()
        if not title:
            raise ValueError("settings.title names the analysis sheet and cannot be blank")
        if len(title) > MAX_SHEET_NAME_LENGTH:
            raise ValueError(
                f"settings.title names the analysis sheet, so Excel limits it to "
                f"{MAX_SHEET_NAME_LENGTH} characters; got {len(title)}"
            )
        if illegal := sorted(ILLEGAL_SHEET_CHARACTERS & set(title)):
            raise ValueError(f"settings.title cannot contain {''.join(illegal)!r} — Excel forbids it in sheet names")
        if title in (DATA_SHEET, PERCENT_SHEET):
            raise ValueError(f"settings.title cannot be {title!r}; that is already a sheet in the report")
        return title

    @property
    def macro_file_name(self) -> str:
        """The macro-enabled workbook actually delivered to the user."""
        return self.file_name.removesuffix(".xlsx") + ".xlsm"


class PharmacyEntry(BaseModel):
    """One row of a profile: a display name and the pharmacy's page URL."""

    model_config = ConfigDict(extra="forbid")

    name: str = ""
    url: str = ""

    @property
    def pharmacy_id(self) -> str:
        """The pharmacy's key on tabletka.by: the last segment of its URL.

        Older links end with the numeric id (``/pharmacies/3563``); since the 2026
        redesign the site links by slug (``/pharmacies/gomelskoe-...-n195-3/``).
        Both are accepted; the client resolves a slug to the numeric id the price
        API wants.
        """
        return self.url.rstrip("/").rsplit("/", 1)[-1]

    @property
    def is_complete(self) -> bool:
        """Whether this row is filled in enough to scrape.

        Blank rows are legal — the UI creates one whenever "Add" is pressed — and are
        skipped rather than rejected (B4: an empty profile used to crash the parse).
        """
        return bool(self.name and self.url)

    @model_validator(mode="after")
    def _url_must_end_with_an_id_or_slug(self) -> PharmacyEntry:
        if self.url and not PHARMACY_KEY.fullmatch(self.pharmacy_id):
            raise ValueError(
                f"pharmacy URL must end with the pharmacy's id or slug, as in "
                f"https://tabletka.by/pharmacies/3563 — got {self.url!r}"
            )
        return self


class Profile(BaseModel):
    """A named set of pharmacies to compare."""

    model_config = ConfigDict(extra="forbid")

    name: str
    pharmacies: list[PharmacyEntry] = Field(default_factory=list)

    @property
    def scrapable(self) -> list[PharmacyEntry]:
        return [entry for entry in self.pharmacies if entry.is_complete]

    @model_validator(mode="after")
    def _pharmacy_names_must_be_unique(self) -> Profile:
        names = [entry.name for entry in self.scrapable]
        duplicates = sorted({name for name in names if names.count(name) > 1})
        if duplicates:
            raise ValueError(
                f"profile {self.name!r} has duplicate pharmacy names: {duplicates}; "
                "names label columns in the report and must be distinguishable"
            )
        return self


class RequestConfig(BaseModel):
    """Where the tabletka.by price API lives, plus any extra headers to send.

    The API is public: unlike the pre-2026 endpoint it needs no session cookie and
    no CSRF token, only an ``Origin`` header the client derives from ``url``.
    """

    model_config = ConfigDict(extra="forbid")

    url: HttpUrl = HttpUrl(DEFAULT_PRICE_API)
    headers: dict[str, str] = Field(default_factory=dict)
    """Extra headers sent with every request. Normally empty."""

    @model_validator(mode="before")
    @classmethod
    def _migrate_the_legacy_endpoint(cls, value: Any) -> Any:
        """Accept a ``request`` section written for the pre-2026 site.

        That section carried a form-encoded ``data`` payload with a ``_csrf`` token
        and the browser's whole header set — a session ``Cookie``, a form
        ``Content-Type``, ``host``. None of it applies to the JSON API, and the form
        ``Content-Type`` would actively break it, so a legacy section is dropped
        in favour of the defaults (keeping only a non-legacy URL, which is how tests
        point the client at a local endpoint). The next save writes the clean shape
        and so also removes the stale credentials from disk.
        """
        if not isinstance(value, dict) or not ("data" in value or _is_legacy_url(value.get("url"))):
            return value
        url = value.get("url")
        return {} if url is None or _is_legacy_url(url) else {"url": url}

    @property
    def endpoint(self) -> str:
        """The URL to actually POST to: the configured one, with a trailing slash.

        tabletka.by routes carry a mandatory ``/`` suffix (B17): without it the old
        endpoint answered 500. Normalising here rather than on the field keeps
        ``config.json`` round-tripping byte for byte.
        """
        url = str(self.url)
        base, separator, query = url.partition("?")
        return base if base.endswith("/") else f"{base}/{separator}{query}"

    @property
    def origin(self) -> str:
        """``scheme://host[:port]`` of the API — what the ``Origin`` header carries."""
        port = f":{self.url.port}" if self.url.port and self.url.port not in (80, 443) else ""
        return f"{self.url.scheme}://{self.url.host}{port}"

    def pharmacy_lookup_url(self, slug: str) -> str:
        """Where a pharmacy slug is resolved to its numeric id."""
        return f"{self.origin}{PHARMACY_LOOKUP_PATH}{slug}"


def _is_legacy_url(url: Any) -> bool:
    return isinstance(url, str) and LEGACY_PRICE_PATH in url


class AppConfig(BaseModel):
    """The whole of ``config.json``."""

    model_config = ConfigDict(extra="forbid")

    profiles: list[Profile] = Field(default_factory=list)
    settings: ExportSettings = Field(default_factory=ExportSettings)
    request: RequestConfig = Field(default_factory=RequestConfig)

    @field_validator("profiles", mode="before")
    @classmethod
    def _from_disk_mapping(cls, value: Any) -> Any:
        """Accept the on-disk ``{profile name: {pharmacy name: url}}`` shape.

        Profile names are carried through as given, rather than being regenerated as
        "Profile 1..N" on every save (A6).
        """
        if not isinstance(value, dict):
            return value
        return [
            {
                "name": profile_name,
                "pharmacies": [{"name": name, "url": url} for name, url in (entries or {}).items()],
            }
            for profile_name, entries in value.items()
        ]

    @model_validator(mode="after")
    def _profile_names_must_be_unique(self) -> AppConfig:
        names = [profile.name for profile in self.profiles]
        duplicates = sorted({name for name in names if names.count(name) > 1})
        if duplicates:
            raise ValueError(f"duplicate profile names: {duplicates}")
        return self

    @model_serializer
    def _to_disk(self) -> dict[str, Any]:
        """Serialise back to the original on-disk layout."""
        return {
            "profiles": {
                profile.name: {entry.name: entry.url for entry in profile.pharmacies}
                for profile in self.profiles
            },
            "settings": self.settings.model_dump(by_alias=True),
            "request": {
                "url": str(self.request.url),
                "headers": self.request.headers,
            },
        }
