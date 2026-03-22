#!/usr/bin/env python3
"""
Upload an E*TRADE "Download transaction history" export to Google Sheets.

Supports:
  • **CSV** — classic export (metadata lines, then a row starting with TransactionDate).
    Header row is auto-detected unless you pass --skip-rows.
  • **Excel (.xlsx)** — newer E*TRADE format; converted in-process to the same legacy
    columns as the old CSV (requires openpyxl).

Before each upload, existing **data** rows on the target tab are removed so **row 1
(header) is kept** and the tab is not stacked with prior imports. Use
``--keep-existing-temp-rows`` to skip that wipe and prepend again on top of old data.

New **data** rows are inserted at row 2 (your column headers stay in row 1 only;
duplicate header rows from the file are not written).

After a successful upload to the target tab (default **Temp Sheet**), the same workbook is
updated automatically: **EQ** rows are **appended** to **FullImportTrades**, and **OPTN** rows
to **OptionTrades** (read from the staging tab after the import; sorted by TransactionDate;
new rows go below existing data on each destination tab).

Optional **FullTradeAgg** refresh (replaces manual Apps Script): use ``--sync-trade-agg`` to
copy filtered rows from **FullTradeAgg** into **FullTradeDoneTrades** and **FullTradeInProgress**,
or ``--trade-agg-only`` to run only that step (after **FullTradeAgg** has recalculated).
"""

from __future__ import annotations

import argparse
import csv
import os
from pathlib import Path
from typing import Optional

from etrade_sheets_sync.sheets import parse_spreadsheet_id

DEFAULT_SPREADSHEET_TITLE = "Etrade Stock Portfolio"


def _header_line_index(path: Path, skip_rows: Optional[int]) -> int:
    """0-based line index of the CSV header row (TransactionDate…)."""
    if skip_rows is not None:
        return skip_rows
    with open(path, encoding="utf-8", errors="replace") as f:
        for i, line in enumerate(f):
            if i > 200:
                break
            if line.strip().startswith("TransactionDate"):
                return i
    raise SystemExit(
        "Could not find a header line starting with 'TransactionDate'. "
        "Pass --skip-rows with the number of lines to skip before that header row."
    )


def _is_xlsx(path: Path) -> bool:
    return path.suffix.lower() in (".xlsx", ".xlsm")


def _resolve_input_path(explicit: Optional[str]) -> Path:
    if explicit:
        p = Path(explicit).expanduser()
        if not p.is_file():
            raise SystemExit(f"File not found: {p}")
        return p
    downloads = Path.home() / "Downloads"
    candidates: list[Path] = []
    for pattern in (
        "DownloadTxnHistory*.csv",
        "DownloadTxnHistory*.xlsx",
        "DownloadTxnHistory*.xlsm",
    ):
        candidates.extend(downloads.glob(pattern))
    if not candidates:
        raise SystemExit(
            "No DownloadTxnHistory*.csv or *.xlsx in ~/Downloads. "
            "Export from E*TRADE (Accounts → Transactions → Download) or pass --csv PATH."
        )
    chosen = sorted(candidates, key=lambda p: p.stat().st_mtime, reverse=True)[0]
    print(f"Using newest export: {chosen}")
    return chosen


def _norm_worksheet_name(raw: Optional[str]) -> Optional[str]:
    """Empty or whitespace means: use --worksheet index instead."""
    if raw is None:
        return None
    s = str(raw).strip()
    return s if s else None


def main() -> None:
    app_root = Path(__file__).resolve().parent.parent
    default_credentials = app_root / os.environ.get(
        "GOOGLE_SHEETS_CREDENTIALS_BASENAME",
        "ivory-link-377605-08484b9326e3.json",
    )

    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--csv",
        metavar="PATH",
        dest="input_path",
        default=None,
        help="Path to DownloadTxnHistory .csv or .xlsx (default: newest matching file in ~/Downloads)",
    )
    parser.add_argument(
        "--credentials",
        default=os.environ.get("GOOGLE_SHEETS_CREDENTIALS", str(default_credentials)),
        help="Service account JSON (default: %(default)s or GOOGLE_SHEETS_CREDENTIALS)",
    )
    parser.add_argument(
        "--sheet",
        default=os.environ.get("SPREADSHEET_TITLE", DEFAULT_SPREADSHEET_TITLE),
        help="Google Sheets document title (ignored for opening if --sheet-id is set)",
    )
    parser.add_argument(
        "--sheet-id",
        default=os.environ.get("SPREADSHEET_ID", "") or "",
        metavar="ID_OR_URL",
        help="Spreadsheet ID from the URL (.../d/<ID>/edit), or paste the full URL; "
        "more reliable than --sheet. Env: SPREADSHEET_ID.",
    )
    parser.add_argument(
        "--worksheet",
        type=int,
        default=int(os.environ.get("WORKSHEET_INDEX", "0")),
        metavar="N",
        help="Worksheet index when --worksheet-name is not set (0 = first tab, default: %(default)s)",
    )
    parser.add_argument(
        "--worksheet-name",
        default=os.environ.get("WORKSHEET_NAME", "Temp Sheet"),
        metavar="NAME",
        help="Tab name to update (overrides --worksheet). Default: Temp Sheet. "
        "Use an empty string to target by index only. Env: WORKSHEET_NAME.",
    )
    parser.add_argument(
        "--skip-rows",
        type=int,
        default=None,
        metavar="N",
        help="Skip the first N lines of the file, then read the CSV header (default: auto-detect TransactionDate row)",
    )
    parser.add_argument(
        "--keep-existing-temp-rows",
        action="store_true",
        help="Do not delete current data on the target tab before upload (default: clear all rows below the header).",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Parse the CSV and print the dataframe only; do not connect to Google Sheets",
    )
    parser.add_argument(
        "--sync-trade-agg",
        action="store_true",
        help="After import + fan-out, refresh FullTradeDoneTrades and FullTradeInProgress from FullTradeAgg (Python port of your Apps Script).",
    )
    parser.add_argument(
        "--trade-agg-only",
        action="store_true",
        help="Skip CSV/xlsx upload; only run the FullTradeAgg → Done / In Progress sync. "
        "Use when FullTradeAgg has updated and you want to refresh the two tabs without re-importing.",
    )
    parser.add_argument(
        "--trade-agg-spreadsheet-id",
        default=os.environ.get("TRADE_AGG_SPREADSHEET_ID", "") or "",
        metavar="ID_OR_URL",
        help="Spreadsheet that contains FullTradeAgg (default: same as --sheet-id). Env: TRADE_AGG_SPREADSHEET_ID.",
    )
    args = parser.parse_args()

    def _trade_agg_spreadsheet_id() -> str:
        tid = parse_spreadsheet_id(args.trade_agg_spreadsheet_id or args.sheet_id or "")
        if not tid:
            raise SystemExit(
                "Trade agg sync requires --sheet-id or --trade-agg-spreadsheet-id "
                "(spreadsheet containing FullTradeAgg, FullTradeDoneTrades, FullTradeInProgress)."
            )
        return tid

    def _require_credentials() -> Path:
        p = Path(args.credentials).expanduser()
        if not p.is_file():
            raise SystemExit(f"Credentials file not found: {p}")
        return p

    if args.trade_agg_only:
        import gspread

        from etrade_sheets_sync.trade_agg_sync import sync_trade_agg_views

        cred_path = _require_credentials()
        gc = gspread.service_account(filename=str(cred_path))
        sync_trade_agg_views(gc, _trade_agg_spreadsheet_id())
        print("Trade agg views synced (FullTradeDoneTrades + FullTradeInProgress).")
        return

    input_path = _resolve_input_path(args.input_path)
    xlsx = _is_xlsx(input_path)

    if xlsx and args.skip_rows is not None:
        raise SystemExit("--skip-rows applies to CSV only; .xlsx uses the new Excel layout.")

    if args.dry_run:
        import pandas as pd

        from etrade_sheets_sync.sheets import sort_dataframe_by_transaction_date

        if xlsx:
            from etrade_sheets_sync.etrade_xlsx_to_legacy import xlsx_to_legacy_dataframe

            print("Source: Excel (new format) → legacy columns (sorted by TransactionDate)")
            df_preview = xlsx_to_legacy_dataframe(input_path)
            df_preview = sort_dataframe_by_transaction_date(df_preview)
            n = len(df_preview)
            if n == 0:
                print("No data rows in workbook; nothing to upload.")
                return
            print(df_preview.to_string())
        else:
            header_idx = _header_line_index(input_path, args.skip_rows)
            print(f"CSV header line (1-based): {header_idx + 1}")
            df_preview = pd.read_csv(input_path, dtype=str, skiprows=range(header_idx))
            df_preview = sort_dataframe_by_transaction_date(df_preview)
            n = len(df_preview)
            if n == 0:
                print("No data rows in CSV; nothing to upload.")
                return
            print(df_preview.to_string())
        print("[dry-run] Rows are ordered oldest → newest by TransactionDate.")
        sid = parse_spreadsheet_id(args.sheet_id)
        target = sid or args.sheet
        wn = _norm_worksheet_name(args.worksheet_name)
        wdesc = f"name {wn!r}" if wn is not None else f"index {args.worksheet}"
        clear_note = (
            "Would clear all rows below the header on that tab, then "
            if not args.keep_existing_temp_rows
            else "Would keep existing rows and "
        )
        print(
            f"\n[dry-run] {clear_note}prepend {n} data rows at row 2 "
            f"in spreadsheet {target!r}, worksheet {wdesc}."
        )
        print(
            "[dry-run] After that, would fan out from that tab (append at end of each dest): "
            "EQ → FullImportTrades, OPTN → OptionTrades."
        )
        if args.sync_trade_agg:
            print(
                "[dry-run] Would then sync FullTradeAgg → FullTradeDoneTrades / FullTradeInProgress "
                "(same logic as your Apps Script)."
            )
        return

    import pandas as pd

    from etrade_sheets_sync.sheets import (
        _get_worksheet,
        delete_rows_below_header,
        fan_out_security_types_from_worksheet,
        prepend_dataframe,
        sort_dataframe_by_transaction_date,
    )

    if xlsx:
        from etrade_sheets_sync.etrade_xlsx_to_legacy import xlsx_to_legacy_dataframe

        print(f"Converting {input_path.name} (new Excel format) → legacy columns…")
        df = xlsx_to_legacy_dataframe(input_path)
    else:
        header_idx = _header_line_index(input_path, args.skip_rows)
        print(f"CSV header line (1-based): {header_idx + 1}")
        df = pd.read_csv(input_path, dtype=str, skiprows=range(header_idx))
    df = sort_dataframe_by_transaction_date(df)
    print(df)
    print("(Sorted by TransactionDate, oldest → newest.)")

    n = len(df)
    if n == 0:
        print("No data rows; nothing to upload.")
        return

    cred_path = _require_credentials()

    import gspread

    gc = gspread.service_account(filename=str(cred_path))
    sid = parse_spreadsheet_id(args.sheet_id)
    try:
        if sid:
            spreadsheet = gc.open_by_key(sid)
        else:
            spreadsheet = gc.open(args.sheet)
    except gspread.SpreadsheetNotFound as err:
        raise SystemExit(
            "Could not open that spreadsheet.\n"
            "  • If you use --sheet, the title must match exactly (check the browser tab).\n"
            "  • Prefer --sheet-id with the ID from the URL: .../spreadsheets/d/<ID>/edit\n"
            "  • Share the spreadsheet with the service account (client_email in your JSON key).\n"
        ) from err

    wn = _norm_worksheet_name(args.worksheet_name)
    worksheet = _get_worksheet(spreadsheet, args.worksheet, wn)

    print(f"Tab: {worksheet.title!r}")
    if not args.keep_existing_temp_rows:
        removed = delete_rows_below_header(worksheet)
        if removed:
            print(f"Cleared {removed} existing data row(s) below the header (row 1 unchanged).")
        else:
            print("No data rows below the header to clear (header-only or empty tab).")
    print(f"Prepending {n} data rows at row 2 (no duplicate header row from the file).")

    prepend_dataframe(
        gc,
        args.sheet,
        args.worksheet,
        df,
        spreadsheet_id=sid,
        worksheet_name=wn,
        include_column_header=False,
        pause_seconds=2.0,
    )
    print("Sheet updated.")

    counts = fan_out_security_types_from_worksheet(
        gc,
        args.sheet,
        from_worksheet_name=worksheet.title,
        spreadsheet_id=sid,
    )
    for dest, n in counts.items():
        print(f"Fan-out → {dest!r}: appended {n} row(s) at end (sorted by TransactionDate).")

    if args.sync_trade_agg:
        from etrade_sheets_sync.trade_agg_sync import sync_trade_agg_views

        sync_trade_agg_views(gc, _trade_agg_spreadsheet_id())
        print("Trade agg views synced (FullTradeDoneTrades + FullTradeInProgress).")


if __name__ == "__main__":
    main()
