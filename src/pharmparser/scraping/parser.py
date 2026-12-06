"""Turning the price API's JSON into prices.

Pure: takes decoded JSON, returns data. No network, no globals.

Since the 2026 redesign tabletka.by's pharmacy page loads its price list from
``POST /api/drug-availability/drugs-by-pharmacy/`` as JSON, so there is no markup
to scrape any more. The shapes below are taken from responses captured from that
API (``tests/fixtures/live_drugs_page*.json``).

An item is identified by all three of name, form and manufacturer. Dropping the
manufacturer was bug B16: the same drug and pack from two makers sells at two
prices, and keying on name and form alone silently kept whichever came last.
The API's ``name``, ``form`` and ``mnf`` fields carry exactly the text the old
HTML showed, so labels — and with them every existing workbook's rows — are
unchanged by the move. ``form`` is the full pack description; ``formShort``
abbreviates it ("с модиф. высвобождением") and is deliberately not used.
"""

from __future__ import annotations

import logging
from collections.abc import Iterable, Sequence

from pydantic import BaseModel, ConfigDict, Field

logger = logging.getLogger(__name__)


class PriceEntry(BaseModel):
    """One offer for an item. Usually there is exactly one per item."""

    model_config = ConfigDict(extra="ignore")

    price: float | None = None


class DrugItem(BaseModel):
    """One row of a pharmacy's price list, as the API returns it."""

    model_config = ConfigDict(extra="ignore", populate_by_name=True)

    name: str = ""
    form: str = ""
    mnf: str = ""
    """The manufacturer's short name."""
    price_list: list[PriceEntry] = Field(default_factory=list, alias="priceList")


class DrugPage(BaseModel):
    """The API's response envelope for one page of a pharmacy's price list.

    Validated rather than trusted, so an unexpected response fails with a clear
    error at the boundary instead of a KeyError far from the cause (B13).
    """

    model_config = ConfigDict(extra="ignore", populate_by_name=True)

    count_all: int = Field(default=0, alias="countAll")
    """How many items the pharmacy lists in total, across every page."""
    data: list[DrugItem] = Field(default_factory=list)


class DrugPrice(BaseModel):
    model_config = ConfigDict(frozen=True, extra="forbid")

    name: str
    price: float


def item_label(name: str, form: str, maker: str) -> str:
    """How one item is labelled in the report — and keyed for comparison.

    Name, pack and manufacturer, comma-separated, with any missing part left out.
    The manufacturer is what makes the label unique (B16); it goes on the end so
    the report's first column still reads name-first and sorts as it always did.
    """
    return ", ".join(part for part in (name.strip(), form.strip(), maker.strip()) if part)


def item_price(item: DrugItem) -> float | None:
    """The price to report for an item: its cheapest positive offer, if any.

    Every captured item carries exactly one offer; taking the minimum matches the
    "от X р." the old pages showed should the API ever list several.
    """
    prices = [entry.price for entry in item.price_list if entry.price is not None and entry.price > 0]
    return min(prices) if prices else None


def parse_items(items: Iterable[DrugItem]) -> list[DrugPrice]:
    """Extract every priced item from one page of the price list."""
    prices: list[DrugPrice] = []
    skipped = 0
    for item in items:
        price = item_price(item)
        if not item.name.strip() or price is None:
            skipped += 1
            continue
        prices.append(DrugPrice(name=item_label(item.name, item.form, item.mnf), price=price))

    if skipped:
        logger.warning("Skipped %d item(s) without a name or a price", skipped)
    return prices


def parse_prices(pages: Sequence[DrugPage]) -> dict[str, float]:
    """Parse every page of one pharmacy and merge them into label -> price."""
    return merge([parse_items(page.data) for page in pages])


def merge(pages: list[list[DrugPrice]]) -> dict[str, float]:
    """Flatten paginated results into one label -> price mapping.

    Labels include the manufacturer, so rows no longer collapse into one another
    (B16). A label that does repeat is a genuinely identical item; the last wins.
    """
    merged: dict[str, float] = {}
    for page in pages:
        for entry in page:
            merged[entry.name] = entry.price
    return merged
