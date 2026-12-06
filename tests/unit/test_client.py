"""Tests for the HTTP client, against a real endpoint on localhost."""

from __future__ import annotations

import aiohttp
import pytest
from pydantic import HttpUrl

from pharmparser.config import PharmacyEntry, RequestConfig
from pharmparser.scraping import ScrapeError, TabletkaClient

from ..endpoint import LOOKUP_PATH, PRICES_PATH, FakeEndpoint
from ..items import simple_items

ITEMS = simple_items(5.0)
EXPECTED = {
    "Аспирин, таблетки 100мг, Производитель": 5.00,
    "Цитрамон, таблетки N10, Производитель": 5.00,
}


@pytest.fixture
def request_config(endpoint: FakeEndpoint) -> RequestConfig:
    return RequestConfig(url=HttpUrl(endpoint.url))


@pytest.fixture
def entry() -> PharmacyEntry:
    return PharmacyEntry(name="Аптека 1", url="https://tabletka.by/pharmacies/111")


async def make_client(
    request_config: RequestConfig, **kwargs
) -> tuple[TabletkaClient, aiohttp.ClientSession]:
    session = aiohttp.ClientSession()
    return TabletkaClient(request_config, session, backoff=0, **kwargs), session


async def prices(request_config: RequestConfig, entry: PharmacyEntry, **kwargs) -> dict[str, float]:
    client, session = await make_client(request_config, **kwargs)
    try:
        return dict(await client.prices_for(entry))
    finally:
        await session.close()


# -- fetching ------------------------------------------------------------------


async def test_fetches_and_parses_a_single_page(
    request_config: RequestConfig, entry: PharmacyEntry, endpoint: FakeEndpoint
) -> None:
    endpoint.serve("111", ITEMS)
    assert await prices(request_config, entry) == EXPECTED


async def test_a_single_page_list_costs_exactly_one_request(
    request_config: RequestConfig, entry: PharmacyEntry, endpoint: FakeEndpoint
) -> None:
    """The page carries countAll, so no separate count request is needed."""
    endpoint.serve_all(ITEMS)
    await prices(request_config, entry)
    assert len(endpoint.requests) == 1
    assert endpoint.requests[0].page == 1


async def test_paginates_over_the_reported_count(
    request_config: RequestConfig, entry: PharmacyEntry, endpoint: FakeEndpoint
) -> None:
    endpoint.serve("111", ITEMS, count_all=12000)  # 12000 prices at 5000 per page
    await prices(request_config, entry)
    assert [request.page for request in endpoint.requests] == [1, 2, 3]


async def test_the_request_has_the_shape_the_site_sends(
    request_config: RequestConfig, entry: PharmacyEntry, endpoint: FakeEndpoint
) -> None:
    """The same JSON body and headers the site's own pharmacy page sends.

    Without an ``Origin`` header the live API answers 403; no cookie or CSRF token
    is needed any more.
    """
    endpoint.serve_all(ITEMS)
    await prices(request_config, entry)
    sent = endpoint.requests[0]
    assert sent.method == "POST"
    assert sent.path == PRICES_PATH
    assert sent.body == {
        "pharmacyId": 111,
        "pageNumber": 1,
        "limitRows": 5000,
        "sortField": "name",
        "sortDir": "asc",
        "stringFilter": "",
        "categoryId": [],
    }
    assert sent.headers["Origin"] == endpoint.origin
    assert sent.headers["Content-Type"] == "application/json"
    assert "Cookie" not in sent.headers


async def test_configured_extra_headers_are_sent_but_not_the_content_type(
    entry: PharmacyEntry, endpoint: FakeEndpoint
) -> None:
    config = RequestConfig(
        url=HttpUrl(endpoint.url),
        headers={"User-Agent": "Custom/1.0", "Content-Type": "application/x-www-form-urlencoded"},
    )
    endpoint.serve_all(ITEMS)
    assert await prices(config, entry) == EXPECTED
    assert endpoint.requests[0].headers["User-Agent"] == "Custom/1.0"
    assert endpoint.requests[0].headers["Content-Type"] == "application/json"


async def test_uses_the_configured_url(entry: PharmacyEntry, endpoint: FakeEndpoint) -> None:
    """B13: the configured URL used to be ignored for a hardcoded host and path.

    Nothing else is listening on this port, so a request that went anywhere else
    would simply not arrive.
    """
    endpoint.serve_all([])
    await prices(RequestConfig(url=HttpUrl(endpoint.url)), entry)
    assert [request.path for request in endpoint.requests] == [PRICES_PATH]


async def test_an_unknown_pharmacy_id_yields_no_prices(
    request_config: RequestConfig, entry: PharmacyEntry, endpoint: FakeEndpoint
) -> None:
    """The live API answers an unknown id with an empty list, not an error."""
    assert await prices(request_config, entry) == {}


# -- slug URLs -----------------------------------------------------------------


async def test_a_slug_url_is_resolved_to_the_numeric_id(
    request_config: RequestConfig, endpoint: FakeEndpoint
) -> None:
    """Since the 2026 redesign the site links pharmacies by slug."""
    endpoint.slug("gomelskoe-up-farmaciya-apteka-n195-3", 3563)
    endpoint.serve("3563", ITEMS)
    entry = PharmacyEntry(name="A", url="https://tabletka.by/pharmacies/gomelskoe-up-farmaciya-apteka-n195-3/")

    assert await prices(request_config, entry) == EXPECTED
    lookup, price = endpoint.requests
    assert (lookup.method, lookup.path) == ("GET", LOOKUP_PATH + "gomelskoe-up-farmaciya-apteka-n195-3")
    assert price.body["pharmacyId"] == 3563


async def test_a_slug_is_resolved_once_per_session(request_config: RequestConfig, endpoint: FakeEndpoint) -> None:
    endpoint.slug("some-pharmacy", 7)
    endpoint.serve("7", ITEMS)
    entry = PharmacyEntry(name="A", url="https://tabletka.by/pharmacies/some-pharmacy")
    client, session = await make_client(request_config)
    try:
        await client.prices_for(entry)
        await client.prices_for(entry)
    finally:
        await session.close()
    assert [request.method for request in endpoint.requests] == ["GET", "POST", "POST"]


async def test_an_unknown_slug_points_at_the_config(request_config: RequestConfig, endpoint: FakeEndpoint) -> None:
    entry = PharmacyEntry(name="A", url="https://tabletka.by/pharmacies/no-such-pharmacy")
    with pytest.raises(ScrapeError, match="check the pharmacy URL"):
        await prices(request_config, entry, retries=3)
    assert len(endpoint.requests) == 1, "a 404 must not be retried"


# -- failures ------------------------------------------------------------------


async def test_retries_then_succeeds(
    request_config: RequestConfig, entry: PharmacyEntry, endpoint: FakeEndpoint
) -> None:
    endpoint.serve("111", ITEMS)
    endpoint.fail_next(503)
    assert await prices(request_config, entry) == EXPECTED
    assert len(endpoint.requests) == 2  # the failure, then the page


async def test_gives_up_after_the_retry_budget(
    request_config: RequestConfig, entry: PharmacyEntry, endpoint: FakeEndpoint
) -> None:
    endpoint.fail(500)
    with pytest.raises(ScrapeError, match="after 2 attempts"):
        await prices(request_config, entry, retries=2)
    assert len(endpoint.requests) == 2


async def test_reports_the_pharmacy_in_the_error(
    request_config: RequestConfig, entry: PharmacyEntry, endpoint: FakeEndpoint
) -> None:
    """B6: failures used to vanish — the errors list was never populated."""
    endpoint.fail(500)
    with pytest.raises(ScrapeError, match="pharmacy 111"):
        await prices(request_config, entry, retries=1)


@pytest.mark.parametrize("status", [400, 401, 403])
async def test_a_refused_request_fails_fast_and_says_so(
    status: int, request_config: RequestConfig, entry: PharmacyEntry, endpoint: FakeEndpoint
) -> None:
    """Retrying cannot help, and "403 Forbidden" on its own tells the user nothing."""
    endpoint.fail(status)
    with pytest.raises(ScrapeError, match="changed its API"):
        await prices(request_config, entry, retries=3)
    assert len(endpoint.requests) == 1, "a 4xx must not be retried"


@pytest.mark.parametrize("status", [429, 408])
async def test_throttling_and_timeouts_are_still_retried(
    status: int, request_config: RequestConfig, entry: PharmacyEntry, endpoint: FakeEndpoint
) -> None:
    endpoint.serve("111", ITEMS)
    endpoint.fail_next(status)
    assert await prices(request_config, entry) == EXPECTED
    assert len(endpoint.requests) == 2  # the rejection, then the page


async def test_a_malformed_response_is_reported_not_retried(
    request_config: RequestConfig, entry: PharmacyEntry, endpoint: FakeEndpoint
) -> None:
    endpoint.serve_all([{"name": "A", "priceList": "not a list"}])
    with pytest.raises(ScrapeError, match="unexpected response"):
        await prices(request_config, entry, retries=3)
    assert len(endpoint.requests) == 1
