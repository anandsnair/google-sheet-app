# google-sheet-app

Python tools to import **E\*TRADE** transaction exports into **Google Sheets**, fan out rows by security type, optionally refresh **FullTradeAgg**-derived tabs, and record **daily portfolio** values on a **DailyValue** tab.

---

## What it does

| Piece | Purpose |
|--------|--------|
| **`src/GoogleSheet.py`** | Main import script: reads a CSV or Excel (`DownloadTxnHistory…`) export, sorts by **`TransactionDate`**, writes to a staging tab (default **Temp Sheet**), then **fans out** **EQ** → **FullImportTrades** and **OPTN** → **OptionTrades**. |
| **Clear staging tab** | Before each upload, **all rows below row 1 are deleted** (headers stay). Use `--keep-existing-temp-rows` to keep old data and prepend again. |
| **`etrade_sheets_sync` package** | Shared helpers (`sheets.py`, Excel → legacy conversion, OAuth client for E\*TRADE API). |
| **`python -m etrade_sheets_sync …`** | CLI subcommands: **authorize**, **list-accounts**, **sync** (API → Sheets), **test-sheets**, **daily-value**. |
| **Trade agg sync** | Optional `--sync-trade-agg` on `GoogleSheet.py`: copies from **FullTradeAgg** into **FullTradeDoneTrades** and **FullTradeInProgress** (same idea as a manual Apps Script). `--trade-agg-only` runs only that step. |
| **Daily value** | `daily-value` subcommand updates **DailyValue** (`D2`, columns **A:B**, **U:V:W**, **Z:AA:AB**) from your portfolio total and cells on **OptionTradeAgg** / **Summary**. |

---

## Prerequisites

- **Python 3.10+**
- A **Google Cloud service account** JSON key with access to your spreadsheet(s). Share each spreadsheet with the service account **client email** (`client_email` in the JSON).
- **Do not commit** JSON keys to git.

---

## Setup

From the `google-sheet-app` directory:

```bash
python3 -m venv .venv
source .venv/bin/activate   # Windows: .venv\Scripts\activate
pip install -r requirements.txt
pip install -e .
```

Installing with **`pip install -e .`** lets you run `python -m etrade_sheets_sync …` without setting `PYTHONPATH`.

**Alternative (no install):** add `src` to `PYTHONPATH`:

```bash
export PYTHONPATH=src
```

---

## Environment variables (optional)

Hardcoded defaults in the repo (tab names, fan-out targets, credential filename) can be overridden without editing code.

### Google auth & spreadsheets

| Variable | Used for |
|----------|----------|
| `GOOGLE_SHEETS_CREDENTIALS` | Full path to the service account JSON. |
| `GOOGLE_SHEETS_CREDENTIALS_BASENAME` | Filename only, under `google-sheet-app/` (default `ivory-link-377605-08484b9326e3.json`) when `GOOGLE_SHEETS_CREDENTIALS` is not set. |
| `SPREADSHEET_ID` | Spreadsheet ID or URL (`--sheet-id`). |
| `SPREADSHEET_TITLE` | Document title when opening by name; also default for `etrade_sheets_sync sync` / `test-sheets` `--sheet`. |
| `WORKSHEET_NAME` | Target tab for import / sync (`Temp Sheet` default in `GoogleSheet.py`). |
| `WORKSHEET_INDEX` | Zero-based tab index when name is not set. |
| `TRADE_AGG_SPREADSHEET_ID` | Workbook for trade-agg when it differs from `SPREADSHEET_ID`. |

### Fan-out (EQ / OPTN → destination tabs)

| Variable | Used for |
|----------|----------|
| `FANOUT_SECURITY_ROUTES` | Comma-separated `SecurityType:TabName` pairs. Example: `EQ:FullImportTrades,OPTN:OptionTrades`. If unset, built-in defaults apply. |

### Trade agg (`--sync-trade-agg` / `trade-agg-only`)

| Variable | Default | Meaning |
|----------|---------|--------|
| `TRADE_AGG_SOURCE_SHEET` | `FullTradeAgg` | Source tab |
| `TRADE_AGG_DONE_SHEET` | `FullTradeDoneTrades` | Done trades tab |
| `TRADE_AGG_IN_PROGRESS_SHEET` | `FullTradeInProgress` | In-progress tab |
| `TRADE_AGG_CLEAR_MAX_COLUMN` | `10` | Columns A–this index cleared on dest (J = 10). |

### Daily value (`daily-value` subcommand)

| Variable | Default |
|----------|---------|
| `DAILY_VALUE_SHEET` | `DailyValue` |
| `DAILY_VALUE_OPTION_SHEET` | `OptionTradeAgg` |
| `DAILY_VALUE_SUMMARY_SHEET` | `Summary` |
| `DAILY_VALUE_OPTION_CELL` | `E1` |
| `DAILY_VALUE_SUMMARY_CELL` | `F10` |

### E\*TRADE API / Excel (see code for full list)

| Variable | Used for |
|----------|----------|
| `ETRADE_LEGACY_OPTN` | Set to `1` / `true` for legacy OPTN column behavior in Excel conversion. |

---

## Main import: `GoogleSheet.py`

Typical flow: **pick export** → **clear Temp Sheet data (keep header)** → **prepend new rows** → **append EQ/OPTN to destination tabs** → optionally **trade agg sync**.

```bash
cd google-sheet-app
source .venv/bin/activate

PYTHONPATH=src python src/GoogleSheet.py \
  --csv '/path/to/DownloadTxnHistory.xlsx' \
  --sheet-id 'https://docs.google.com/spreadsheets/d/YOUR_SPREADSHEET_ID/edit' \
  --worksheet-name 'Temp Sheet' \
  --sync-trade-agg
```

If `--csv` is omitted, the script uses the **newest** `DownloadTxnHistory*.csv` / `*.xlsx` / `*.xlsm` under `~/Downloads`.

### Useful flags

| Flag | Meaning |
|------|--------|
| `--dry-run` | Parse file and print the dataframe; no Google API calls. |
| `--keep-existing-temp-rows` | Do **not** clear rows below the header before upload. |
| `--sync-trade-agg` | After import + fan-out, refresh **FullTradeDoneTrades** / **FullTradeInProgress** from **FullTradeAgg**. |
| `--trade-agg-only` | Only run trade-agg sync (no file import). Requires `--sheet-id` or `TRADE_AGG_SPREADSHEET_ID`. |
| `--trade-agg-spreadsheet-id` | Workbook that contains **FullTradeAgg** (defaults to same as `--sheet-id`). |

Your spreadsheet must include tabs such as **Temp Sheet**, **FullImportTrades**, **OptionTrades**, and (for trade agg) **FullTradeAgg**, **FullTradeDoneTrades**, **FullTradeInProgress** as you use them.

---

## E\*TRADE API CLI (`etrade_sheets_sync`)

```bash
python -m etrade_sheets_sync authorize          # OAuth; save tokens
python -m etrade_sheets_sync list-accounts        # Print accountIdKey values
python -m etrade_sheets_sync sync --dry-run       # Fetch transactions; optional Sheets write
python -m etrade_sheets_sync test-sheets        # Check Google access to a spreadsheet
```

Configure OAuth consumer keys and account IDs via env vars or `--help` on each subcommand.

---

## Daily portfolio value

Updates the **DailyValue** worksheet: **D2**, new rows in **A:B**, **U:V:W** (options total from **OptionTradeAgg**, day-over-day in **W**), **Z:AA:AB** (summary value from **Summary**, day-over-day in **AB**).

```bash
python -m etrade_sheets_sync daily-value \
  --sheet-id 'https://docs.google.com/spreadsheets/d/YOUR_SPREADSHEET_ID/edit' \
  --portfolio-value '195,565.83'
```

Or read the total from a cell instead of typing it:

```bash
python -m etrade_sheets_sync daily-value \
  --sheet-id 'YOUR_SPREADSHEET_ID_OR_URL' \
  --portfolio-cell 'Summary!B1'
```

See `python -m etrade_sheets_sync daily-value --help` for **OptionTradeAgg** / **Summary** cell names and `--dry-run`.

---

## Project layout

```
google-sheet-app/
  README.md
  requirements.txt
  pyproject.toml
  src/
    GoogleSheet.py                 # CLI: import + fan-out + optional trade agg
    etrade_sheets_sync/
      __main__.py                  # CLI entry: authorize, sync, daily-value, …
      sheets.py                    # Google Sheets helpers, fan-out, clear-below-header
      trade_agg_sync.py            # FullTradeAgg → Done / In Progress
      daily_value.py               # DailyValue tab updates
      etrade_client.py             # E*TRADE OAuth + REST
      etrade_xlsx_to_legacy.py     # New Excel export → legacy columns
```

---

## Troubleshooting

- **`No module named etrade_sheets_sync`:** Run `pip install -e .` from `google-sheet-app`, or set `PYTHONPATH=src`.
- **`SpreadsheetNotFound`:** Share the file with the service account email from your JSON key; prefer **--sheet-id** with the ID from the URL.
- **Fan-out / trade agg errors:** Ensure destination tabs exist and names match (including spaces).
