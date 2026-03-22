"""
CLI: authorize E*TRADE OAuth, list accounts, sync transactions to Google Sheets.

Examples:
  cd google-sheet-app && PYTHONPATH=src python -m etrade_sheets_sync authorize
  PYTHONPATH=src python -m etrade_sheets_sync list-accounts
  PYTHONPATH=src python -m etrade_sheets_sync sync --dry-run
  PYTHONPATH=src python -m etrade_sheets_sync test-sheets
  PYTHONPATH=src python -m etrade_sheets_sync test-sheets --write-sample
  PYTHONPATH=src python -m etrade_sheets_sync daily-value --sheet-id <ID> --portfolio-value 195565.83
"""

from __future__ import annotations

import argparse
import os
from datetime import date, datetime, timedelta, timezone
from pathlib import Path

import gspread
import pandas as pd

from etrade_sheets_sync.etrade_client import (
    DEFAULT_TOKEN_PATH,
    authorize_interactive,
    iter_transactions,
    list_accounts,
    load_session,
    yyyymmdd_to_mmddyyyy,
)
from etrade_sheets_sync.sheets import (
    _get_worksheet,
    parse_spreadsheet_id,
    prepend_dataframe,
    replace_worksheet_with_dataframe,
    sort_dataframe_by_transaction_date,
)

TRADE_ONLY_TYPES = frozenset(
    {"Bought", "Sold", "Bought To Cover", "Sold Short"}
)

DEFAULT_TEST_SHEET_TITLE = "E*TRADE API Sync Test"


def _default_credentials_path() -> Path:
    # __file__ = .../google-sheet-app/src/etrade_sheets_sync/__main__.py
    root = Path(__file__).resolve().parent.parent.parent
    name = os.environ.get(
        "GOOGLE_SHEETS_CREDENTIALS_BASENAME",
        "ivory-link-377605-08484b9326e3.json",
    )
    return root / name


def _env(key: str, default: str) -> str:
    v = os.environ.get(key)
    return v if v is not None and v != "" else default


def _worksheet_name_arg(s: str):
    """Empty means use worksheet index instead."""
    s = (s or "").strip()
    return s or None


def _cmd_authorize(args: argparse.Namespace) -> None:
    ck = _env("ETRADE_CONSUMER_KEY", args.consumer_key or "")
    cs = _env("ETRADE_CONSUMER_SECRET", args.consumer_secret or "")
    if not ck or not cs:
        raise SystemExit(
            "Set ETRADE_CONSUMER_KEY and ETRADE_CONSUMER_SECRET "
            "(or pass --consumer-key / --consumer-secret)."
        )
    base = args.base_url or _env(
        "ETRADE_BASE_URL",
        "https://apisb.etrade.com" if args.sandbox else "https://api.etrade.com",
    )
    authorize_interactive(ck, cs, base, args.sandbox, Path(args.token_path))


def _cmd_list_accounts(args: argparse.Namespace) -> None:
    ck = _env("ETRADE_CONSUMER_KEY", args.consumer_key or "")
    cs = _env("ETRADE_CONSUMER_SECRET", args.consumer_secret or "")
    if not ck or not cs:
        raise SystemExit("Set ETRADE_CONSUMER_KEY and ETRADE_CONSUMER_SECRET.")
    base = args.base_url or _env(
        "ETRADE_BASE_URL",
        "https://apisb.etrade.com" if args.sandbox else "https://api.etrade.com",
    )
    session = load_session(ck, cs, base, args.sandbox, Path(args.token_path))
    for acc in list_accounts(session, base):
        key = acc.get("accountIdKey", "")
        desc = acc.get("accountDesc", "")
        aid = acc.get("accountId", "")
        print(f"{key}\taccountId={aid}\t{desc}")


def _parse_dates(args: argparse.Namespace) -> tuple[str, str]:
    if args.start_date and args.end_date:
        start = args.start_date
        end = args.end_date
    elif args.start_date or args.end_date:
        raise SystemExit("Provide both --start-date and --end-date, or neither (uses --days).")
    else:
        end_d = date.today()
        start_d = end_d - timedelta(days=args.days)
        start = start_d.isoformat()
        end = end_d.isoformat()
    return yyyymmdd_to_mmddyyyy(start), yyyymmdd_to_mmddyyyy(end)


def _cmd_sync(args: argparse.Namespace) -> None:
    ck = _env("ETRADE_CONSUMER_KEY", args.consumer_key or "")
    cs = _env("ETRADE_CONSUMER_SECRET", args.consumer_secret or "")
    if not ck or not cs:
        raise SystemExit("Set ETRADE_CONSUMER_KEY and ETRADE_CONSUMER_SECRET.")

    account_key = _env("ETRADE_ACCOUNT_ID_KEY", args.account or "")
    if not account_key:
        raise SystemExit(
            "Set ETRADE_ACCOUNT_ID_KEY to the accountIdKey string, "
            "or pass --account. Use: python -m etrade_sheets_sync list-accounts"
        )

    base = args.base_url or _env(
        "ETRADE_BASE_URL",
        "https://apisb.etrade.com" if args.sandbox else "https://api.etrade.com",
    )
    session = load_session(ck, cs, base, args.sandbox, Path(args.token_path))

    start_mmdd, end_mmdd = _parse_dates(args)
    print(f"Fetching transactions {start_mmdd}–{end_mmdd} for account {account_key} …")

    rows = []
    for row in iter_transactions(session, base, account_key, start_mmdd, end_mmdd):
        if args.trade_only and row["TransactionType"] not in TRADE_ONLY_TYPES:
            continue
        rows.append(row)

    columns = [
        "transactionId",
        "TransactionDate",
        "TransactionType",
        "SecurityType",
        "Symbol",
        "Quantity",
        "Amount",
        "Price",
        "Commission",
        "Description",
    ]
    df = pd.DataFrame(rows, columns=columns)
    df = df.astype(str)
    df = sort_dataframe_by_transaction_date(df)
    print(df)
    print("(Sorted by TransactionDate, oldest → newest.)")
    if df.empty:
        print("No transactions in range; nothing to upload.")
        return

    if args.dry_run:
        print("[dry-run] Skipping Google Sheets update.")
        return

    cred = Path(args.credentials).expanduser()
    if not cred.is_file():
        raise SystemExit(f"Google credentials not found: {cred}")

    gc = gspread.service_account(filename=str(cred))
    sheet_title = _env("SPREADSHEET_TITLE", args.sheet)
    sid = parse_spreadsheet_id(args.sheet_id or "")

    wn = _worksheet_name_arg(args.worksheet_name)
    if args.mode == "prepend":
        prepend_dataframe(
            gc,
            sheet_title,
            args.worksheet,
            df,
            spreadsheet_id=sid,
            worksheet_name=wn,
            include_column_header=False,
        )
    else:
        replace_worksheet_with_dataframe(
            gc,
            sheet_title,
            args.worksheet,
            df,
            spreadsheet_id=sid,
            worksheet_name=wn,
        )

    print(f"Updated spreadsheet {sheet_title!r} ({args.mode}).")


def _cmd_test_sheets(args: argparse.Namespace) -> None:
    """Verify service-account access: open spreadsheet, read tab info; optionally prepend a test row."""
    cred = Path(args.credentials).expanduser()
    if not cred.is_file():
        raise SystemExit(f"Google credentials not found: {cred}")

    sheet_title = _env("SPREADSHEET_TITLE", args.sheet)
    gc = gspread.service_account(filename=str(cred))
    try:
        sh = gc.open(sheet_title)
    except gspread.SpreadsheetNotFound as e:
        raise SystemExit(
            f"Spreadsheet {sheet_title!r} not found or not shared with the service account. "
            f"Create it and share with the client_email in your JSON key.\n{e}"
        ) from e

    wn = _worksheet_name_arg(args.worksheet_name)
    ws = _get_worksheet(sh, args.worksheet, wn)
    print(f"Opened: {sheet_title!r}")
    print(f"Worksheet: {ws.title!r}  rows={ws.row_count} cols={ws.col_count}")

    sample = ws.get("A1:J5")
    if sample:
        print("First rows (up to 5):")
        for i, row in enumerate(sample, start=1):
            print(f"  {i}: {row}")
    else:
        print("(worksheet appears empty in A1:J5)")

    if args.write_sample:
        ts = datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S UTC")
        df = pd.DataFrame(
            [
                {
                    "transactionId": f"test-{ts}",
                    "TransactionDate": "01/01/2000",
                    "TransactionType": "TEST",
                    "SecurityType": "",
                    "Symbol": "TEST",
                    "Quantity": "0",
                    "Amount": "0",
                    "Price": "0",
                    "Commission": "0",
                    "Description": f"etrade_sheets_sync test-sheets write @ {ts}",
                }
            ]
        ).astype(str)
        prepend_dataframe(
            gc,
            sheet_title,
            args.worksheet,
            df,
            worksheet_name=wn,
            include_column_header=False,
        )
        print("Prepended one sample row (same path as sync / CSV upload).")


def _cmd_daily_value(args: argparse.Namespace) -> None:
    cred = Path(args.credentials).expanduser()
    if not cred.is_file():
        raise SystemExit(f"Google credentials not found: {cred}")

    sid = parse_spreadsheet_id(args.sheet_id or "")
    if not sid:
        raise SystemExit("--sheet-id is required (spreadsheet ID or URL).")

    from etrade_sheets_sync.daily_value import parse_portfolio_value_arg, run_daily_value_update

    pv = None
    if args.portfolio_value:
        pv = parse_portfolio_value_arg(args.portfolio_value)

    as_of = date.fromisoformat(args.as_of) if args.as_of else None

    gc = gspread.service_account(filename=str(cred))
    run_daily_value_update(
        gc,
        sid,
        portfolio_value=pv,
        portfolio_cell=args.portfolio_cell or None,
        daily_sheet_name=args.daily_sheet,
        option_sheet_name=args.option_sheet,
        summary_sheet_name=args.summary_sheet,
        option_value_cell=args.option_cell,
        summary_value_cell=args.summary_cell,
        as_of=as_of,
        dry_run=args.dry_run,
    )
    if not args.dry_run:
        print("DailyValue updated (D2; new rows in A:B, U:V:W, Z:AA:AB).")


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--sandbox",
        action="store_true",
        help="Use sandbox API host (https://apisb.etrade.com). Must match authorize.",
    )
    parser.add_argument(
        "--consumer-key",
        default="",
        help="E*TRADE API consumer key (or ETRADE_CONSUMER_KEY)",
    )
    parser.add_argument(
        "--consumer-secret",
        default="",
        help="E*TRADE API consumer secret (or ETRADE_CONSUMER_SECRET)",
    )
    parser.add_argument(
        "--base-url",
        default="",
        help="Override REST API base URL (or ETRADE_BASE_URL)",
    )
    parser.add_argument(
        "--token-path",
        default=str(DEFAULT_TOKEN_PATH),
        help=f"OAuth token JSON path (default: {DEFAULT_TOKEN_PATH})",
    )

    sub = parser.add_subparsers(dest="command", required=True)

    p_auth = sub.add_parser("authorize", help="Open browser; save OAuth tokens once")
    p_auth.set_defaults(func=_cmd_authorize)

    p_list = sub.add_parser("list-accounts", help="Print accountIdKey for each account")
    p_list.set_defaults(func=_cmd_list_accounts)

    p_sync = sub.add_parser("sync", help="Fetch transactions and update Google Sheets")
    p_sync.add_argument(
        "--account",
        default="",
        help="accountIdKey (or set ETRADE_ACCOUNT_ID_KEY)",
    )
    p_sync.add_argument(
        "--start-date",
        default="",
        metavar="YYYY-MM-DD",
        help="Range start (with --end-date). Default: today minus --days",
    )
    p_sync.add_argument(
        "--end-date",
        default="",
        metavar="YYYY-MM-DD",
        help="Range end (with --start-date). Default: today",
    )
    p_sync.add_argument(
        "--days",
        type=int,
        default=30,
        help="If no explicit dates: go back this many days from today (default: 30)",
    )
    p_sync.add_argument(
        "--trade-only",
        action="store_true",
        help="Only rows whose transaction type is equity trade (Bought/Sold/shorts)",
    )
    p_sync.add_argument(
        "--sheet",
        default=_env("SPREADSHEET_TITLE", DEFAULT_TEST_SHEET_TITLE),
        help=f"Spreadsheet title (default: {DEFAULT_TEST_SHEET_TITLE!r}; env SPREADSHEET_TITLE)",
    )
    p_sync.add_argument(
        "--sheet-id",
        default=_env("SPREADSHEET_ID", ""),
        metavar="ID_OR_URL",
        help="Spreadsheet ID or URL (env SPREADSHEET_ID). Recommended when opening by ID.",
    )
    p_sync.add_argument(
        "--worksheet",
        type=int,
        default=int(_env("WORKSHEET_INDEX", "0")),
        help="Worksheet index when --worksheet-name is not set (0 = first tab)",
    )
    p_sync.add_argument(
        "--worksheet-name",
        default=_env("WORKSHEET_NAME", ""),
        metavar="NAME",
        help="Tab name (overrides --worksheet). Env: WORKSHEET_NAME.",
    )
    p_sync.add_argument(
        "--credentials",
        default=_env("GOOGLE_SHEETS_CREDENTIALS", str(_default_credentials_path())),
        help="Service account JSON path",
    )
    p_sync.add_argument(
        "--mode",
        choices=("prepend", "replace"),
        default="prepend",
        help="prepend: insert at row 2 like CSV import; replace: clear sheet and write all",
    )
    p_sync.add_argument(
        "--dry-run",
        action="store_true",
        help="Fetch and print only; do not write to Google Sheets",
    )
    p_sync.set_defaults(func=_cmd_sync)

    p_test = sub.add_parser(
        "test-sheets",
        help="Verify Google Sheets credentials and access (no E*TRADE API)",
    )
    p_test.add_argument(
        "--sheet",
        default=_env("SPREADSHEET_TITLE", DEFAULT_TEST_SHEET_TITLE),
        help=f"Spreadsheet title (default: {DEFAULT_TEST_SHEET_TITLE!r}; env SPREADSHEET_TITLE)",
    )
    p_test.add_argument(
        "--worksheet",
        type=int,
        default=int(_env("WORKSHEET_INDEX", "0")),
        help="Worksheet index when --worksheet-name is not set (0 = first tab)",
    )
    p_test.add_argument(
        "--worksheet-name",
        default=_env("WORKSHEET_NAME", ""),
        metavar="NAME",
        help="Tab name (overrides --worksheet). Env: WORKSHEET_NAME.",
    )
    p_test.add_argument(
        "--credentials",
        default=_env("GOOGLE_SHEETS_CREDENTIALS", str(_default_credentials_path())),
        help="Service account JSON path",
    )
    p_test.add_argument(
        "--write-sample",
        action="store_true",
        help="Prepend one labeled test row (exercises insert + set_with_dataframe)",
    )
    p_test.set_defaults(func=_cmd_test_sheets)

    p_dv = sub.add_parser(
        "daily-value",
        help="Update DailyValue tab: D2, append A:B / U:V:W / Z:AA:AB (see module doc)",
    )
    p_dv.add_argument(
        "--sheet-id",
        default=_env("SPREADSHEET_ID", ""),
        metavar="ID_OR_URL",
        help="Spreadsheet ID or URL (env SPREADSHEET_ID)",
    )
    p_dv.add_argument(
        "--credentials",
        default=_env("GOOGLE_SHEETS_CREDENTIALS", str(_default_credentials_path())),
        help="Service account JSON path",
    )
    p_dv.add_argument(
        "--portfolio-value",
        default="",
        metavar="AMOUNT",
        help="Total portfolio value for D2 and column B (e.g. 195565.83 or '195,565.83'). "
        "Omit if using --portfolio-cell.",
    )
    p_dv.add_argument(
        "--portfolio-cell",
        default="",
        metavar="Sheet!Cell",
        help="Read portfolio total from this cell (e.g. 'Summary!B1') instead of --portfolio-value.",
    )
    p_dv.add_argument(
        "--daily-sheet",
        default=_env("DAILY_VALUE_SHEET", "DailyValue"),
        metavar="NAME",
        help="Worksheet name (default: DailyValue; env DAILY_VALUE_SHEET)",
    )
    p_dv.add_argument(
        "--option-sheet",
        default=_env("DAILY_VALUE_OPTION_SHEET", "OptionTradeAgg"),
        metavar="NAME",
        help="Worksheet for options total cell (env DAILY_VALUE_OPTION_SHEET)",
    )
    p_dv.add_argument(
        "--summary-sheet",
        default=_env("DAILY_VALUE_SUMMARY_SHEET", "Summary"),
        metavar="NAME",
        help="Worksheet for summary cell (env DAILY_VALUE_SUMMARY_SHEET)",
    )
    p_dv.add_argument(
        "--option-cell",
        default=_env("DAILY_VALUE_OPTION_CELL", "E1"),
        metavar="A1",
        help="Cell on option sheet → column V (env DAILY_VALUE_OPTION_CELL)",
    )
    p_dv.add_argument(
        "--summary-cell",
        default=_env("DAILY_VALUE_SUMMARY_CELL", "F10"),
        metavar="A1",
        help="Cell on summary sheet → column AA (env DAILY_VALUE_SUMMARY_CELL)",
    )
    p_dv.add_argument(
        "--as-of",
        default="",
        metavar="YYYY-MM-DD",
        help="Use this date instead of today (for testing)",
    )
    p_dv.add_argument(
        "--dry-run",
        action="store_true",
        help="Print planned writes only",
    )
    p_dv.set_defaults(func=_cmd_daily_value)

    args = parser.parse_args()
    args.func(args)


if __name__ == "__main__":
    main()
