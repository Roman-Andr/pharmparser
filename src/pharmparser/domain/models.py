"""Core domain model.

Deliberately free of I/O and presentation concerns: no openpyxl, no customtkinter,
no COM, no network. Everything here is directly unit-testable.
"""

from __future__ import annotations

from collections.abc import Iterable, Mapping
from typing import Self

from pydantic import BaseModel, ConfigDict, model_validator


class Pharmacy(BaseModel):
    """A pharmacy whose prices are being compared.

    ``id`` is the stable identity (the numeric id from the tabletka.by URL) and is
    what the price table is keyed by. ``name`` is only ever a display label, so two
    pharmacies may legitimately share one — see B14 in docs/REFACTOR_PLAN.md, where
    conflating the two misaligned the exported sheet.
    """

    model_config = ConfigDict(frozen=True, extra="forbid")

    id: str
    name: str


class PriceTable(BaseModel):
    """Prices for a set of pharmacies.

    The first pharmacy is the *reference*: every comparison in
    :mod:`pharmparser.domain.analysis` is expressed relative to it.
    """

    model_config = ConfigDict(frozen=True, extra="forbid")

    pharmacies: tuple[Pharmacy, ...]
    prices: Mapping[str, Mapping[str, float]]
    """Pharmacy id -> item name -> price."""

    @model_validator(mode="after")
    def _validate_pharmacy_ids(self) -> Self:
        if not self.pharmacies:
            raise ValueError("a price table needs at least one pharmacy")
        ids = [pharmacy.id for pharmacy in self.pharmacies]
        duplicates = {pid for pid in ids if ids.count(pid) > 1}
        if duplicates:
            raise ValueError(f"duplicate pharmacy ids: {sorted(duplicates)}")
        missing = [pid for pid in ids if pid not in self.prices]
        if missing:
            raise ValueError(f"no prices supplied for pharmacy ids: {missing}")
        return self

    @classmethod
    def build(cls, entries: Iterable[tuple[Pharmacy, Mapping[str, float]]]) -> PriceTable:
        pharmacies: list[Pharmacy] = []
        prices: dict[str, Mapping[str, float]] = {}
        for pharmacy, item_prices in entries:
            pharmacies.append(pharmacy)
            prices[pharmacy.id] = dict(item_prices)
        return cls(pharmacies=tuple(pharmacies), prices=prices)

    @property
    def reference(self) -> Pharmacy:
        """The pharmacy every other one is compared against."""
        return self.pharmacies[0]

    @property
    def competitors(self) -> tuple[Pharmacy, ...]:
        return self.pharmacies[1:]

    def prices_for(self, pharmacy: Pharmacy) -> Mapping[str, float]:
        return self.prices.get(pharmacy.id, {})

    def price_of(self, pharmacy: Pharmacy, item: str) -> float | None:
        """The price of ``item``, or ``None`` when the pharmacy does not stock it.

        ``None`` replaces the old "Нет" sentinel string, which used to travel inside
        otherwise-numeric columns (B9).
        """
        return self.prices_for(pharmacy).get(item)

    def assortment(self, pharmacy: Pharmacy) -> int:
        return len(self.prices_for(pharmacy))

    def item_names(self) -> list[str]:
        """Every item stocked by any pharmacy, sorted case-insensitively."""
        names: set[str] = set()
        for pharmacy in self.pharmacies:
            names.update(self.prices_for(pharmacy))
        return sorted(names, key=str.lower)
