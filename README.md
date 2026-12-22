# TapScraper

<p align="center">
  <img src="assets/tapscraper-logo.jpeg" alt="TapScraper data extractor and tracker logo" width="230">
</p>

<p align="center"><strong>A local tap.az listing tracker with a desktop interface, SQLite history, and Excel export.</strong></p>

TapScraper collects listing information from selected tap.az categories and stores it in a local SQLite database. It can revisit listing details, track changes between runs, identify listings that disappear, and export saved data to Excel. Use the Tkinter desktop interface or the command line.

## Desktop interface

The dashboard lets you choose a collection mode and categories, set a listing limit, tune worker counts and request delay, and view run logs and database totals.

<img src="assets/screenshots/tapscraper-dashboard.png" alt="TapScraper desktop dashboard" width="1000">

## What it tracks

- Listing ID, title, price, region, category, URL, and shop ID when provided by the source.
- First and most recent observation times, listing update time, activity status, and removal time.
- Detail-page properties, view counts, and the earliest observed photo timestamp when available.
- Per-run snapshots and events such as new listings, price changes, renewals, detail changes, removals, and reappearances.
- Run records and category-level totals for reviewing collection history.

The app creates or updates its SQLite schema automatically. A full run only checks for missing listings after a complete collection; incomplete or stopped runs skip that removal check.

## Collection modes

| Mode | What it does |
| --- | --- |
| **Full** | Collects listing pages for selected categories, updates the database, and fetches details unless **No Details** is selected. |
| **Details Only** | Refreshes details for active listings already in the database. |
| **Excel Export** | Exports the saved records for selected categories to an `.xlsx` file. |

Five category slugs are included by default: `ev-ve-bag-ucun`, `elektronika`, `neqliyyat`, `hobbi-ve-asude`, and `usaqlar-ucun`. The GUI also has **All** and **None** category buttons.

## Requirements

- Python 3.9 or newer is recommended.
- Tkinter is needed for the desktop interface. If Tkinter is unavailable, the command-line modes can still run.
- The standard library provides the default HTTP client and SQLite support.

Optional packages:

- `curl_cffi` can be used for Chrome-like TLS impersonation when the site challenges standard requests.
- `playwright` plus its Chrome browser can enable automatic browser-based Cloudflare cookie refresh.
- `openpyxl` is required for Excel export only.

Install optional support as needed:

```bash
python -m pip install curl_cffi openpyxl
python -m pip install playwright
python -m playwright install chrome
```

## Run the desktop app

From the project folder:

```bash
python TapScraper.py
```

The GUI includes:

- **Mode:** Full, Details Only, or Excel Export.
- **Categories:** select one or more categories, or use **All** / **None**.
- **DB File:** choose the SQLite database path.
- **Limit:** optionally limit listings in Full mode or detail pages in Details Only mode.
- **List Workers / Detail Workers:** control concurrent listing and detail requests.
- **Delay (s):** set the delay between listing requests per worker.
- **No Details:** skip detail-page requests during a Full run.
- **Auto Cookie:** allow a browser challenge refresh when a Cloudflare challenge is detected.
- **Logs / Database Stats:** watch progress and inspect totals by category.

Avoid running two write jobs against the same database at the same time.

## Command-line examples

Open the GUI:

```bash
python TapScraper.py
```

Collect all categories, including details:

```bash
python TapScraper.py full -c all
```

Collect selected categories with a limit and skip details:

```bash
python TapScraper.py full -c elektronika,neqliyyat --limit 500 --no-details
```

Refresh details for existing active listings:

```bash
python TapScraper.py details -c all --limit 200
```

Export saved electronics listings to Excel:

```bash
python TapScraper.py excel -c elektronika
```

Use a different database file:

```bash
python TapScraper.py full -c all --db my-listings.db
```

## Data and session files

By default, the application writes `tapaz.db` in the current working directory. The database contains the listings, snapshots, events, and collection runs. Excel exports are written to the current directory unless an output path is provided in code.

Cloudflare cookies are temporary session data. The packaged source does not include a hard-coded cookie. If automatic refresh is enabled and Playwright resolves a challenge, the app may save a refreshed session in `tapaz_cookie.json`; the browser profile is stored in `tapaz_browser_profile/`. Keep both private and do not commit them. The included `.gitignore` excludes these files, database files, and Excel exports.

## Responsible use

Use the tool only where you have permission and in a way that follows tap.az's current terms and applicable rules. Keep request rates reasonable, use the delay setting, and stop or reduce concurrency if the site returns rate-limit or access-denied responses. Site page structure and anti-bot behavior can change, so collection may need maintenance over time.

## Project files

```text
.
├── TapScraper.py
├── assets/
│   ├── tapscraper-logo.jpeg
│   └── screenshots/
│       └── tapscraper-dashboard.png
├── .gitignore
├── LICENSE
└── README.md
```

## License

Released under the MIT License. See [LICENSE](LICENSE).
