# Parser fixtures

## Captured from tabletka.by

`live_drugs_page.json`, `live_drugs_page_2.json` and `live_drugs_page_3.json` are
verbatim responses from `POST /api/drug-availability/drugs-by-pharmacy/` — the JSON
API the site's pharmacy page uses since its 2026 redesign — captured on 2026-12-06
for pharmacies 3563, 381 and 1953 with `limitRows=10`. The API is public, so they
hold no credentials of any kind.

They are the parser's ground truth. `test_a_real_page_parses_to_the_labels_the_old_html_gave`
pins that the labels built from them are exactly what the pre-2026 HTML parser read
for the same pharmacy, so existing workbooks keep lining up.

## Synthetic items elsewhere

Tests that need a price list rather than a fixture build one with `tests/items.py`,
whose template mirrors the captured items. `test_the_test_items_match_the_captured_items`
keeps the two in step.

## Refreshing a capture

```bash
curl -s -X POST https://tabletka.by/api/drug-availability/drugs-by-pharmacy/ \
  -H 'Content-Type: application/json' -H 'Origin: https://tabletka.by' \
  -d '{"pharmacyId":3563,"pageNumber":1,"limitRows":10,"sortField":"name","sortDir":"asc","stringFilter":"","categoryId":[]}' \
  | python -m json.tool --no-ensure-ascii > live_drugs_page.json
```

Without the `Origin` header the API answers 403. Keep the response body verbatim.

## Other fixtures

- `real_world_config.json` — a real user's pre-2026 `config.json` with the session
  cookie and CSRF token redacted. It pins the migration of the old `request` section.
- `golden_grids.json` — the three exported sheets as data, pinned by
  `tests/unit/test_grids_golden.py`.
