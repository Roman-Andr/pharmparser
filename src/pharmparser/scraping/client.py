"""HTTP access to the tabletka.by price API."""

from __future__ import annotations

import asyncio
import logging
from collections.abc import Callable, Mapping
from contextlib import AbstractAsyncContextManager
from types import TracebackType

import aiohttp
from pydantic import BaseModel, ConfigDict, ValidationError

from ..config import PharmacyEntry, RequestConfig
from .parser import DrugPage, parse_prices

logger = logging.getLogger(__name__)

PAGE_SIZE = 5000
"""Items per request. A real pharmacy lists 3500-5000, so this is usually one page."""
DEFAULT_TIMEOUT = aiohttp.ClientTimeout(total=120, connect=15, sock_read=60)
DEFAULT_RETRIES = 3
DEFAULT_BACKOFF = 1.0

RETRYABLE_STATUSES = frozenset({408, 429})
"""4xx codes worth a second try. Every other 4xx is the request's own fault."""

REFUSED_STATUSES = frozenset({400, 401, 403})
"""What the API answers when it rejects the request itself — for instance when the
``Origin`` header is missing, which is how it tells the site's own page from others."""

REFUSED_HINT = (
    "tabletka.by refused the request; the site has probably changed its API again — "
    "check for a PharmParser update"
)

FORBIDDEN_HEADERS = frozenset({"content-type", "content-length", "host", "cookie"})
"""Configured headers that are never forwarded: the client sets the first three
itself, and the API needs no session."""


class ScrapeError(Exception):
    """A pharmacy could not be scraped. Carries a message meant for the user."""


class _PharmacyDetails(BaseModel):
    """The part of ``/api/pharmacy/display/<slug>`` the client needs."""

    model_config = ConfigDict(extra="ignore")

    id: int


class TabletkaClient:
    """Fetches a pharmacy's full price list, one page at a time.

    The configured URL is honoured (B13); requests time out, are retried on
    transient failures, and have their status checked.
    """

    def __init__(
        self,
        config: RequestConfig,
        session: aiohttp.ClientSession,
        *,
        retries: int = DEFAULT_RETRIES,
        backoff: float = DEFAULT_BACKOFF,
    ) -> None:
        self._config = config
        self._session = session
        self._retries = retries
        self._backoff = backoff
        self._ids: dict[str, int] = {}
        extra = {key: value for key, value in config.headers.items() if key.lower() not in FORBIDDEN_HEADERS}
        self._headers = {
            "Accept": "application/json",
            # The API answers 403 to a request that carries neither.
            "Origin": config.origin,
            "Referer": f"{config.origin}/",
            **extra,
        }

    async def _request[T: BaseModel](
        self,
        what: str,
        send: Callable[[], AbstractAsyncContextManager[aiohttp.ClientResponse]],
        model: type[T],
        explain: Callable[[aiohttp.ClientResponseError], str],
    ) -> T:
        """Send one request with retries, and validate the JSON it returns."""
        last_error: Exception | None = None
        for attempt in range(1, self._retries + 1):
            try:
                async with send() as response:
                    response.raise_for_status()
                    body = await response.json(content_type=None)
                return model.model_validate(body)
            except aiohttp.ClientResponseError as error:
                # A 4xx will answer the same way however often it is asked; retrying
                # only delays the report and hammers the server.
                if error.status < 500 and error.status not in RETRYABLE_STATUSES:
                    raise ScrapeError(explain(error)) from error
                last_error = error
            except ValidationError as error:
                raise ScrapeError(f"{what}: unexpected response from tabletka.by — {REFUSED_HINT}") from error
            except (TimeoutError, aiohttp.ClientError, ValueError) as error:
                last_error = error

            if attempt == self._retries:
                break
            delay = self._backoff * 2 ** (attempt - 1)
            logger.warning("Request for %s failed (%s); retrying in %.1fs", what, last_error, delay)
            await asyncio.sleep(delay)

        raise ScrapeError(f"could not fetch {what} after {self._retries} attempts: {last_error}") from last_error

    @staticmethod
    def _explain(key: str, error: aiohttp.ClientResponseError) -> str:
        """Turn a bare status code into something the user can act on."""
        if error.status in REFUSED_STATUSES:
            return f"pharmacy {key}: HTTP {error.status} — {REFUSED_HINT}"
        if error.status == 404:
            return f"pharmacy {key}: HTTP 404 — no such pharmacy; check the pharmacy URL in your config"
        return f"pharmacy {key}: HTTP {error.status} {error.message}"

    async def pharmacy_id(self, entry: PharmacyEntry) -> int:
        """The numeric id the price API wants, resolving a slug URL if need be."""
        key = entry.pharmacy_id
        if key.isdigit():
            return int(key)
        if key not in self._ids:
            details = await self._request(
                f"pharmacy {key}",
                lambda: self._session.get(self._config.pharmacy_lookup_url(key), headers=self._headers),
                _PharmacyDetails,
                lambda error: self._explain(key, error),
            )
            logger.debug("Pharmacy %s has id %d", key, details.id)
            self._ids[key] = details.id
        return self._ids[key]

    async def _page(self, key: str, pharmacy_id: int, page: int) -> DrugPage:
        payload = {
            "pharmacyId": pharmacy_id,
            "pageNumber": page,
            "limitRows": PAGE_SIZE,
            "sortField": "name",
            "sortDir": "asc",
            "stringFilter": "",
            "categoryId": [],
        }
        return await self._request(
            f"prices for pharmacy {key} (page {page})",
            lambda: self._session.post(self._config.endpoint, json=payload, headers=self._headers),
            DrugPage,
            lambda error: self._explain(key, error),
        )

    async def prices_for(self, entry: PharmacyEntry) -> Mapping[str, float]:
        """Fetch and parse every page of one pharmacy's price list.

        The first page carries ``countAll`` itself, so there is no separate count
        request.
        """
        key = entry.pharmacy_id
        pharmacy_id = await self.pharmacy_id(entry)
        first = await self._page(key, pharmacy_id, page=1)
        page_count = max(1, -(-first.count_all // PAGE_SIZE))
        logger.info("%s: %d prices across %d page(s)", entry.name, first.count_all, page_count)

        rest = [await self._page(key, pharmacy_id, page=page) for page in range(2, page_count + 1)]
        return parse_prices([first, *rest])


class ClientSessionFactory:
    """Owns the aiohttp session so callers do not have to."""

    def __init__(self, config: RequestConfig, *, timeout: aiohttp.ClientTimeout = DEFAULT_TIMEOUT) -> None:
        self._config = config
        self._timeout = timeout
        self._session: aiohttp.ClientSession | None = None

    async def __aenter__(self) -> TabletkaClient:
        self._session = aiohttp.ClientSession(timeout=self._timeout)
        return TabletkaClient(self._config, self._session)

    async def __aexit__(
        self,
        exc_type: type[BaseException] | None,
        exc: BaseException | None,
        tb: TracebackType | None,
    ) -> None:
        if self._session is not None:
            await self._session.close()
            self._session = None
