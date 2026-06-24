# Metal Expo contact scraper

This project scrapes the Metal Expo 2026 exhibitor list, visits each listed
company website, and extracts public email addresses and phone numbers from the
homepage and likely contact pages.

## Setup

```powershell
python -m venv .venv
.\.venv\Scripts\python -m pip install -r requirements.txt
```

## Run a small test

```powershell
.\.venv\Scripts\python scraper.py --limit 5 --delay 2
```

## Run all exhibitors

```powershell
.\.venv\Scripts\python scraper.py --delay 2
```

Results are written to `outputs/metalexpo_contacts.xlsx` by default. The Excel
file has filters, frozen headers, clickable website links, wrapped contact
fields, and colored status cells.

Useful options:

- `--limit 5`: only process the first 5 exhibitors.
- `--start 20`: skip the first 20 exhibitors.
- `--delay 2`: wait 2 seconds between company websites.
- `--fresh`: ignore cached HTML and fetch pages again.
- `--cache-max-age-hours 24`: reuse cached pages only while they are fresh.
- `--output outputs/test.xlsx`: choose a different Excel path.
- `--output outputs/test.csv`: write CSV instead of Excel.

Notes:

- Social media links are skipped.
- Placeholder emails containing values such as `example` are ignored.
- If a listed URL fails on a subpage, the scraper retries from the domain root.
- If a site has a broken SSL certificate chain, the scraper retries that URL once
  without certificate verification.
