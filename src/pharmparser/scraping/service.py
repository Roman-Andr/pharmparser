"""Fanning out across the pharmacies in a profile."""

from __future__ import annotations

import asyncio
import logging
from collections.abc import Callable, Mapping, Sequence

from ..config import PharmacyEntry, RequestConfig
from ..domain import Pharmacy, PriceTable
from .client import ClientSessionFactory, ScrapeError
from .protocols import PriceSource

logger = logging.getLogger(__name__)

DEFAULT_CONCURRENCY = 8
"""Simultaneous in-flight pharmacies.

The old implementation opened one OS *process* per pharmacy via
``multiprocessing.Pool(len(codes))`` for work that is purely I/O bound — and
crashed outright on an empty profile, because ``Pool(0)`` is an error (B4).
"""


type ProgressFn = Callable[[PharmacyEntry, BaseException | None], None]
"""Told as each pharmacy finishes: the entry, and the error if it failed.

Called on the event loop's thread, so a GUI must marshal it to its own.
"""


class NoPharmaciesError(Exception):
    """Raised when a profile has nothing to scrape."""


async def collect(
    source: PriceSource,
    entries: Sequence[PharmacyEntry],
    *,
    concurrency: int = DEFAULT_CONCURRENCY,
    on_progress: ProgressFn | None = None,
) -> PriceTable:
    """Scrape every entry concurrently and assemble a :class:`PriceTable`.

    Failures are reported together rather than silently swallowed: the previous
    ``ParserEngine.errors`` list was never appended to, so the error path had
    nothing to show (B6).
    """
    scrapable = [entry for entry in entries if entry.is_complete]
    if not scrapable:
        raise NoPharmaciesError(
            "this profile has no pharmacies with both a name and a URL — add one before parsing"
        )

    semaphore = asyncio.Semaphore(max(1, concurrency))

    async def run(entry: PharmacyEntry) -> Mapping[str, float]:
        async with semaphore:
            try:
                prices = await source.prices_for(entry)
            except Exception as error:
                if on_progress is not None:
                    on_progress(entry, error)
                raise
        if on_progress is not None:
            on_progress(entry, None)
        return prices

    results = await asyncio.gather(*(run(entry) for entry in scrapable), return_exceptions=True)

    failures = [
        f"{entry.name}: {result}"
        for entry, result in zip(scrapable, results, strict=True)
        if isinstance(result, BaseException)
    ]
    if failures:
        raise ScrapeError("Some pharmacies could not be parsed:\n  " + "\n  ".join(failures))

    return PriceTable.build(
        (Pharmacy(id=entry.pharmacy_id, name=entry.name), prices)
        for entry, prices in zip(scrapable, results, strict=True)
        if not isinstance(prices, BaseException)
    )


async def scrape_profile(
    request: RequestConfig,
    entries: Sequence[PharmacyEntry],
    *,
    concurrency: int = DEFAULT_CONCURRENCY,
    on_progress: ProgressFn | None = None,
) -> PriceTable:
    """Open a session and scrape one profile's worth of pharmacies."""
    async with ClientSessionFactory(request) as client:
        return await collect(client, entries, concurrency=concurrency, on_progress=on_progress)
