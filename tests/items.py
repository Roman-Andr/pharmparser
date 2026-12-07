"""Price-list items for tests, shaped like the live API's.

Mirrors ``tests/fixtures/live_drugs_page.json``, which was captured from
``POST https://tabletka.by/api/drug-availability/drugs-by-pharmacy/``: each item
carries ``name``, ``form``, ``mnf`` and a ``priceList`` of offers, among fields the
parser ignores. ``test_parser.py`` asserts this template still has the captured
item's keys, so a change in the API shows up as a failing test rather than as an
empty report.
"""

from __future__ import annotations

from typing import Any


def item(name: str, form: str, price: float | None, *, maker: str = "Производитель", uid: int = 1) -> dict[str, Any]:
    """One price-list item, as the API returns it. ``price=None`` gives no offer."""
    offers = [] if price is None else [
        {
            "lsNum": 0,
            "isFirstPosition": True,
            "price": price,
            "amount": 0,
            "dateUpdate": "2026-12-06T20:46:33",
            "dateSupply": 0,
            "dateShelf": 0,
            "typeShowPrice": 2,
            "typeShowAmount": 0,
        }
    ]
    return {
        "uid": uid,
        "name": name,
        "slug": f"item-{uid}",
        "form": form,
        "formShort": form,
        "mnf": maker,
        "mnfSlug": "maker",
        "mnn": "",
        "mnnSlug": "",
        "country": "Беларусь",
        "otcRx": 0,
        "isInKit": False,
        "divisibility": 0,
        "numberForm": 0,
        "categoryId": 1,
        "categoryName": "Лекарственные препараты",
        "categorySlug": "lekarstvennye-preparaty",
        "priceList": offers,
    }


def simple_items(price: float = 5.0) -> list[dict[str, Any]]:
    """Two priced items — the default stand-in for a pharmacy's price list."""
    return [
        item("Аспирин", "таблетки 100мг", price, uid=1),
        item("Цитрамон", "таблетки N10", price, uid=2),
    ]
