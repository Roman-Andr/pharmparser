# PharmParser

> Desktop application for parsing and comparing drug prices from [tabletka.by](https://tabletka.by)
> pharmacies. Exports results to a formatted Excel workbook.

---

## Features

- Parse prices from many pharmacies at once, concurrently
- Compare every price against a reference pharmacy, with colour-coded differences
- Multi-profile support — save different pharmacy sets and switch between them
- Export to `.xlsx`, or to `.xlsm` with VBA sort/filter buttons — both on any platform
- A GUI built with CustomTkinter, and a headless CLI running the same pipeline

---

## Requirements

- Python 3.14+
- [`uv`](https://github.com/astral-sh/uv)

The package installs and runs on Linux, macOS and Windows, macro buttons included:
the `.xlsm` is assembled in Python, so no Excel install is involved.

---

## Installation

```bash
git clone https://github.com/Roman-Andr/pharmparser.git
cd pharmparser
uv sync
```

> The `.xlsm` is built in Python — no Excel needed. Excel still has to *trust* the
> macros when you open the file: allow content when prompted, or unblock the file in
> its file properties. Pass `--use-excel` to have Excel itself write the workbook
> over COM instead (Windows only, and needs the Trust Center's "Trust access to the
> VBA project object model").

---

## Configuration

```bash
cp config.json.example config.json
```

```jsonc
{
  "profiles": {
    "Profile 1": {
      "Аптека 1": "https://tabletka.by/pharmacies/3563"  // pharmacy page URL (id or slug)
    }
  },
  "settings": {
    "green": "19CF1F",     // fill for a competitor price above the reference
    "red": "E81737",       // fill for a competitor price below the reference
    "title": "Анализ",     // names the summary sheet and the workbook
    "fileName": "data.xlsx",
    "colWidth": 50,        // width of the item-name column
    "cellWidth": 15,       // width of a price column
    "diffWidth": 10        // width of a "Разница" column
  }
}
```

The first pharmacy in a profile is the **reference**: every other one is compared against
it. Paste a pharmacy's address straight from the browser: both the old numeric links
(`https://tabletka.by/pharmacies/3563`) and the slug links the site uses since its 2026
redesign (`https://tabletka.by/pharmacies/gomelskoe-up-farmaciya-apteka-n195-3/`) work.
Values are validated on load, and a bad one names itself — a malformed colour, a
non-positive width, a pharmacy URL without an id or slug, a `title` Excel would reject as
a sheet name, or two pharmacies in one profile sharing a display name.

### No session needed

Prices come from the JSON API tabletka.by's own pharmacy page uses
(`POST /api/drug-availability/drugs-by-pharmacy/`). It needs no login, cookie or CSRF
token, so there is nothing to copy out of DevTools and nothing that expires.

An optional `request` section overrides the API URL or adds headers; it is normally
left out:

```jsonc
"request": {
  "url": "https://tabletka.by/api/drug-availability/drugs-by-pharmacy/",
  "headers": {}
}
```

A `config.json` written for the pre-2026 site — `request` naming
`/ajax-request/reload-pharmacy-price` with a `Cookie` and `_csrf` — still loads: that
section is replaced by the defaults, and the next save drops the stale credentials from
the file.

### Environment overrides

| Variable | Overrides |
| --- | --- |
| `PHARMPARSER_FILE_NAME` | `settings.fileName` |

`config.json`, `.env` and the cache files are all git-ignored by name. The ignore rule is
deliberately narrow rather than a blanket `*.json`, which used to swallow test fixtures
too — so check what you are committing if you add JSON of your own.

---

## Usage

```bash
uv run pharmparser        # GUI (same as: uv run python -m pharmparser)
uv run pharmparser-cli    # headless
```

In the GUI: pick or create a profile in the sidebar (click its title to rename it),
add pharmacy cards with a name and a tabletka.by URL, and press **Собрать цены**
(or <kbd>F5</kbd> / <kbd>Ctrl</kbd>+<kbd>Enter</kbd>; <kbd>Ctrl</kbd>+<kbd>N</kbd> adds a
pharmacy). Rows are checked as you type — an invalid URL or a repeated name is marked
red and blocks the run — and each card shows its own progress while prices are
collected. The workbook opens when it is ready, and **Открыть отчёт** reopens it.

Turn on **Брать цены из кэша** to reuse the last scrape for that profile instead of
hitting the network — the cache is per profile and entirely opt-in. The window starts
in the dark theme; the theme and the cache switch are remembered in
`.pharmparser-ui.json` beside `config.json`, which never changes for them.

The CLI runs the same pipeline:

```bash
uv run pharmparser-cli --profile "Основной" --output report.xlsx
uv run pharmparser-cli --macros    # also add the VBA buttons (any platform)
uv run pharmparser-cli --cache     # reuse this profile's cached prices
uv run pharmparser-cli --help
```

Every run also appends to a rotating `pharmparser.log` beside the config file, which is
the thing to look at — or ask a user for — when something goes wrong.

### What is in the workbook

| Sheet | Contents |
| --- | --- |
| `Данные` | One row per item: the reference price, then each competitor's price and the difference in roubles |
| `Проценты` | The same layout, with differences as a percentage of the reference price |
| `settings.title` | Assortment sizes, items cheapest everywhere, unique items, and a per-competitor breakdown |

An item is labelled `name, pack, manufacturer` — the manufacturer is on the end so the
column still reads and sorts by drug name. It is part of the label because the same drug
and pack from two makers sells at two prices, and without it one of them was silently
dropped (about 1 % of rows).

A blank difference cell means the comparison is undefined — one of the two pharmacies does
not stock the item. That is distinct from a difference of `0`, which means the prices match.

With `--macros` the two price sheets also carry buttons: **Apply Filters** / **Remove Filters**,
and an up/down pair over each difference column.

---

## Architecture

The rule that holds the layout together: **the domain layer imports nothing from
`openpyxl`, `customtkinter`, `win32com`, or the network.**

```bash
pharmparser/
├── src/pharmparser/
│   ├── __main__.py            # GUI entry point
│   ├── cli.py                 # headless entry point
│   ├── controller.py          # state + use cases, driven by both front ends
│   ├── domain/                # pure model + analysis (no I/O, no frameworks)
│   │   ├── models.py          # Pharmacy, PriceTable
│   │   └── analysis.py        # comparisons, market summary
│   ├── config/                # pydantic schema, loader, paths, env overrides
│   ├── scraping/              # async client, pure HTML parser, fan-out service
│   ├── export/
│   │   ├── grids.py           # pure sheet builders (content + layout)
│   │   ├── xlsx_writer.py     # the only module that knows openpyxl
│   │   ├── protocols.py       # the Exporter contract
│   │   └── vba/               # macro buttons: VBA compiler, .xlsm packer, COM injector
│   ├── cache.py               # per-profile scrape cache
│   ├── logging_.py            # console + rotating file logging
│   ├── platform_.py           # OS capability probes
│   └── ui/                    # CustomTkinter window, widgets and design tokens
├── packaging/                 # PyInstaller entry points
├── tests/                     # unit, integration, fixtures
├── docs/REFACTOR_PLAN.md      # findings, target architecture, phase outcomes
├── pharmparser.spec           # PyInstaller build definition
└── config.json.example
```

Four ideas carry the design:

1. **Grids, not worksheets.** A sheet's content and layout are built as data by pure
   functions, so the report is testable without Excel. `xlsx_writer` is the only module
   that touches openpyxl.
2. **VBA is an optional post-step.** openpyxl always writes a valid `.xlsx`; the macro
   buttons are injected afterwards by driving Excel over COM. `pythoncom` and `win32com`
   are imported lazily, so the package stays importable — and testable — everywhere.
3. **A controller between the front ends and the use cases.** Both the GUI and the CLI
   drive the same `Controller`, so they cannot drift apart, and it runs headless.
4. **Validated config.** Explicit models with actionable errors, atomic saves, and the
   on-disk format preserved exactly, so existing `config.json` files keep working.

See [`docs/REFACTOR_PLAN.md`](docs/REFACTOR_PLAN.md) for the findings behind all of this
and what each phase changed.

---

## Releases and updating

Tagged versions are published to [GitHub Releases](https://github.com/Roman-Andr/pharmparser/releases)
with a Windows and a Linux binary of both the GUI and the CLI, plus a `SHA256SUMS`
file and a build provenance attestation.

### Cutting a release

Version numbers are not chosen by hand. Every push to `main` updates a standing
**Release PR** carrying the next version and the changelog earned since the last
release, worked out from the commit prefixes (`fix:` bumps the patch, `feat:` the
minor — see [CONTRIBUTING](CONTRIBUTING.md#commit-messages)).

Releasing is merging that PR. That tags the version, writes `CHANGELOG.md`, builds
the binaries and attaches them.

So: nothing to remember, and nothing published until you merge. Merges to `main`
that are not the Release PR publish nothing — CI uploads binaries as workflow
artifacts for testing instead. Releases are what the auto-updater follows, so they
stay deliberate.

`workflow_dispatch` on the Release workflow rebuilds and re-attaches assets for an
existing tag, if a build ever needs redoing.

### Updating

The packaged app checks for a newer release shortly after it starts and offers it;
it never replaces itself without being asked. The download is verified against the
published `SHA256SUMS` before anything is run, and any release URL outside GitHub is
refused. Running from a source checkout skips the check entirely.

The headless binary can be asked directly, and installs nothing:

```bash
pharmparser-cli --check-update
```

> The binaries are **not code-signed**, so Windows SmartScreen warns on first run.
> The checksum protects a download from corruption or tampering in transit; the trust
> root is still GitHub account security, not a certificate. Signing needs a paid
> certificate.

---

## Troubleshooting

**"tabletka.by refused the request"** — the API answered 400/401/403. It does this
to requests that do not look like they come from the site's own page, so the most
likely cause is that the site changed its API again; check for a PharmParser update.
The app fails fast on this rather than retrying.

**"check the pharmacy URL"** — the site does not know that pharmacy slug. Copy the
address again from the pharmacy's page, as in
`https://tabletka.by/pharmacies/gomelskoe-up-farmaciya-apteka-n195-3/`.

**A pharmacy shows up with no prices at all** — the API answers an unknown numeric
id with an empty list rather than an error. Check the id in the URL.

**The report opened without the sort and filter buttons** — the workbook was written
as `.xlsx` rather than `.xlsm`. Pass `--macros` on the CLI, and check the log for a
line about the VBA project.

**Excel warns about macros on first open** — expected. The workbook carries a VBA
project, and Excel blocks macros in files downloaded from the internet until you
allow the content, or unblock the file in its properties.

---

## Development

See [CONTRIBUTING.md](CONTRIBUTING.md). The short version:

```bash
uv sync --all-groups     # runtime + dev + build dependencies
uv run ruff check .      # lint
uv run mypy              # type check
uv run pytest            # tests
uv run pre-commit install
```

The GUI smoke tests need a display and skip without one. On a headless machine:

```bash
xvfb-run -a uv run pytest
```

### Building a binary

```bash
uv run pyinstaller pharmparser.spec
```

Produces `dist/pharmparser` (GUI, no console) and `dist/pharmparser-cli` (headless), both
single-file. PyInstaller 6.15 is the floor: earlier releases cap out at Python 3.13 and
their bootloader aborts with *Failed to allocate PyConfig structure* on a 3.14 build.

---

## Tech Stack

| Layer | Library |
| --- | --- |
| GUI | [CustomTkinter](https://github.com/TomSchimansky/CustomTkinter) |
| HTTP | `aiohttp` |
| Parsing | `pydantic` (the price API returns JSON) |
| Config | `pydantic`, `pydantic-settings` |
| Export | `openpyxl`, `ms-ovba` (VBA project), `pywin32` (optional Windows COM) |
| Packaging | `pyinstaller` |

---

## License

[MIT](LICENSE)
