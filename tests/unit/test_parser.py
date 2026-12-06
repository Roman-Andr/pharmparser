"""Tests for the pure JSON parser, against responses captured from tabletka.by."""

import json
from pathlib import Path

import pytest

from pharmparser.scraping import DrugItem, DrugPage, DrugPrice, item_label, merge, parse_items, parse_prices

from ..items import item, simple_items

FIXTURES = Path(__file__).parent.parent / "fixtures"
LIVE_PAGES = ["live_drugs_page.json", "live_drugs_page_2.json", "live_drugs_page_3.json"]


def envelope(name: str) -> dict:
    return json.loads((FIXTURES / name).read_text(encoding="utf-8"))


def live_page(name: str) -> DrugPage:
    return DrugPage.model_validate(envelope(name))


def items(*raw: dict) -> list[DrugItem]:
    return [DrugItem.model_validate(entry) for entry in raw]


# -- real captured pages -------------------------------------------------------


@pytest.mark.parametrize("name", LIVE_PAGES)
def test_every_item_of_a_real_page_is_read(name: str) -> None:
    """The ten items a ``limitRows=10`` probe returns all parse."""
    prices = parse_items(live_page(name).data)
    assert len(prices) == 10
    assert all(price.price > 0 for price in prices)
    assert all(price.name.count(", ") >= 2 for price in prices), "name, form and maker"


def test_a_real_page_parses_to_the_labels_the_old_html_gave() -> None:
    """The move to the JSON API must not rename a single report row.

    These labels and prices are exactly what the pre-2026 HTML parser read from
    the same pharmacy, so existing workbooks keep lining up.
    """
    prices = parse_items(live_page("live_drugs_page.json").data)
    assert prices[0] == DrugPrice(
        name="9 Месяцев Фолиевая кислота, таблетки покрытые оболочкой 400мкг N30, Валента",
        price=10.17,
    )
    assert prices[1] == DrugPrice(
        name="911 Дегтярное жидкое мыло, жидкое мыло 250мл N1, Твинс Тэк ЗАО",
        price=6.84,
    )
    assert prices[2] == DrugPrice(name="911 Теймурова паста, паста 50мл N1, Твинс Тэк ЗАО", price=4.36)


@pytest.mark.parametrize("name", LIVE_PAGES)
def test_the_manufacturer_makes_every_label_unique(name: str) -> None:
    """Regression for B16: the same drug and pack from two makers sells at two prices."""
    labels = [price.name for price in parse_items(live_page(name).data)]
    assert len(set(labels)) == len(labels)


@pytest.mark.parametrize("name", LIVE_PAGES)
def test_the_envelope_carries_the_full_count(name: str) -> None:
    page = live_page(name)
    assert page.count_all > len(page.data) == 10


def test_the_test_items_match_the_captured_items() -> None:
    """The shared template in tests/items.py must not drift from the real API.

    Everything else in the suite fakes price lists with that template, so if it
    stops matching what the API sends, those tests would go on passing over data
    the parser could not read.
    """
    live = envelope("live_drugs_page.json")["data"][0]
    fake = simple_items()[0]
    assert set(fake) == set(live)
    assert set(fake["priceList"][0]) == set(live["priceList"][0])


# -- item parsing --------------------------------------------------------------


def test_parses_every_item_with_name_form_and_maker() -> None:
    assert parse_items(items(*simple_items(5.0))) == [
        DrugPrice(name="Аспирин, таблетки 100мг, Производитель", price=5.00),
        DrugPrice(name="Цитрамон, таблетки N10, Производитель", price=5.00),
    ]


def test_items_without_a_price_or_a_name_are_skipped_and_logged(caplog: pytest.LogCaptureFixture) -> None:
    raw = [
        item("Аспирин", "таблетки", 5.0),
        item("Цитрамон", "таблетки", None),
        item("", "таблетки", 3.0),
        item("Ибупрофен", "таблетки", 0.0),
    ]
    with caplog.at_level("WARNING"):
        assert parse_items(items(*raw)) == [DrugPrice(name="Аспирин, таблетки, Производитель", price=5.0)]
    assert "Skipped 3" in caplog.text


def test_the_cheapest_offer_is_reported() -> None:
    """The old pages showed "от X р." — the lowest price — for an item with several."""
    raw = item("Аспирин", "таблетки", 7.0)
    raw["priceList"] = [{**raw["priceList"][0], "price": 7.0}, {**raw["priceList"][0], "price": 5.5}]
    assert parse_items(items(raw)) == [DrugPrice(name="Аспирин, таблетки, Производитель", price=5.5)]


def test_an_item_without_a_form_or_maker_still_yields_a_price() -> None:
    assert parse_items(items(item("Аспирин", "", 5.0, maker=""))) == [DrugPrice(name="Аспирин", price=5.0)]


def test_unknown_fields_are_ignored_and_missing_ones_defaulted() -> None:
    page = DrugPage.model_validate({"countAll": 3, "data": [{"name": "A", "novel": 1}], "extra": True})
    assert page.count_all == 3
    assert page.data[0].price_list == []


def test_an_empty_page_is_not_an_error() -> None:
    assert parse_items([]) == []
    assert parse_prices([DrugPage()]) == {}


def test_pages_are_merged() -> None:
    first = DrugPage.model_validate({"data": [item("A", "", 1.0, maker="")]})
    second = DrugPage.model_validate({"data": [item("B", "", 2.0, maker="")]})
    assert parse_prices([first, second]) == {"A": 1.0, "B": 2.0}


# -- labels and merging --------------------------------------------------------


def test_merge_keeps_the_last_price_for_a_repeated_label() -> None:
    """Only a genuinely identical item — same name, pack and maker — merges."""
    assert merge([[DrugPrice(name="A", price=1.0)], [DrugPrice(name="A", price=9.0)]]) == {"A": 9.0}


def test_two_makers_of_one_drug_stay_apart() -> None:
    """Regression for B16, at the label level."""
    first = item_label("Амлодипин", "таблетки 10мг N30", "Борисовский ЗМП")
    second = item_label("Амлодипин", "таблетки 10мг N30", "Тева")
    assert first != second
    assert first.startswith("Амлодипин, таблетки 10мг N30"), "the name still leads"
    assert merge([[DrugPrice(name=first, price=1.0), DrugPrice(name=second, price=9.0)]]) == {
        first: 1.0,
        second: 9.0,
    }


def test_a_label_leaves_out_the_parts_it_does_not_have() -> None:
    assert item_label("Аспирин", "", "") == "Аспирин"
    assert item_label("Аспирин", "таблетки", "") == "Аспирин, таблетки"
    assert item_label("Аспирин", "", "Bayer") == "Аспирин, Bayer"


def test_a_label_trims_stray_whitespace() -> None:
    assert item_label(" Аспирин ", "таблетки ", " Bayer") == "Аспирин, таблетки, Bayer"


def test_merge_of_nothing_is_empty() -> None:
    assert merge([]) == {}
