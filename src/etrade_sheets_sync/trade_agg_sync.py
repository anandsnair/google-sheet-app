"""
Refresh FullTradeDoneTrades and FullTradeInProgress from FullTradeAgg.

Python equivalent of the user's Apps Script: filter rows by column B (0 = done),
copy A:C into destination sheets, clear prior content, and for In Progress set
formulas on D:H (cell references, same logic as the script).
"""

from __future__ import annotations

import os
from typing import Any, List, Tuple

import gspread

# Default tab names; override with TRADE_AGG_SOURCE_SHEET, TRADE_AGG_DONE_SHEET,
# TRADE_AGG_IN_PROGRESS_SHEET. Clear width: TRADE_AGG_CLEAR_MAX_COLUMN (default 10 = column J).
DEFAULT_SOURCE_SHEET = "FullTradeAgg"
DEFAULT_DONE_SHEET = "FullTradeDoneTrades"
DEFAULT_PROGRESS_SHEET = "FullTradeInProgress"


def _trade_agg_sheet_names() -> Tuple[str, str, str]:
    return (
        os.environ.get("TRADE_AGG_SOURCE_SHEET", DEFAULT_SOURCE_SHEET).strip(),
        os.environ.get("TRADE_AGG_DONE_SHEET", DEFAULT_DONE_SHEET).strip(),
        os.environ.get("TRADE_AGG_IN_PROGRESS_SHEET", DEFAULT_PROGRESS_SHEET).strip(),
    )


def _clear_max_column() -> int:
    return int(os.environ.get("TRADE_AGG_CLEAR_MAX_COLUMN", "10"))


def _open_by_id(gc: gspread.Client, spreadsheet_id: str):
    return gc.open_by_key(spreadsheet_id)


def _normalize_b(row: List[Any]) -> str:
    """Match Apps Script truthiness for column B vs '0'."""
    if len(row) < 2:
        return ""
    v = row[1]
    if v is None:
        return ""
    if isinstance(v, str) and v.strip() == "":
        return ""
    if isinstance(v, (int, float)) and float(v) == 0.0:
        return "0"
    return str(v).strip()


def _is_done_row(row: List[Any]) -> bool:
    col_a = str(row[0]).strip() if len(row) > 0 and row[0] is not None else ""
    return _normalize_b(row) == "0" and col_a != ""


def _is_in_progress_row(row: List[Any]) -> bool:
    return _normalize_b(row) != "0"


def _pad_abc(row: List[Any]) -> List[str]:
    r = [row[i] if i < len(row) else "" for i in range(3)]
    return ["" if c is None else str(c) for c in r]


def _clear_from_row2(worksheet: gspread.Worksheet, max_col: int | None = None) -> None:
    if max_col is None:
        max_col = _clear_max_column()
    values = worksheet.get_all_values()
    if not values or len(values) < 2:
        return
    last_row = len(values)
    end_col_letter = _col_to_a1(max_col)
    worksheet.batch_clear([f"A2:{end_col_letter}{last_row}"])


def _col_to_a1(col_1based: int) -> str:
    n = col_1based
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def _write_abc_block(worksheet: gspread.Worksheet, rows: List[List[Any]]) -> None:
    if not rows:
        return
    body = [_pad_abc(r) for r in rows]
    end = len(rows) + 1
    worksheet.update(f"A2:C{end}", body, value_input_option="USER_ENTERED")


def _apply_in_progress_formulas(worksheet: gspread.Worksheet, num_data_rows: int) -> None:
    """D:H formulas using row-relative refs (same intent as the Apps Script)."""
    if num_data_rows <= 0:
        return
    last = num_data_rows + 1
    d_vals: List[List[str]] = []
    e_vals: List[List[str]] = []
    f_vals: List[List[str]] = []
    g_vals: List[List[str]] = []
    h_vals: List[List[str]] = []
    for r in range(2, last + 1):
        d_vals.append([f"=ABS(C{r}/B{r})"])
        e_vals.append([f'=GOOGLEFINANCE(A{r},"price")'])
        f_vals.append([f"=B{r}*E{r}"])
        g_vals.append([f"=C{r}+F{r}"])
        h_vals.append([f"=(E{r}-D{r})/D{r}"])

    worksheet.update(f"D2:D{last}", d_vals, value_input_option="USER_ENTERED")
    worksheet.update(f"E2:E{last}", e_vals, value_input_option="USER_ENTERED")
    worksheet.update(f"F2:F{last}", f_vals, value_input_option="USER_ENTERED")
    worksheet.update(f"G2:G{last}", g_vals, value_input_option="USER_ENTERED")
    worksheet.update(f"H2:H{last}", h_vals, value_input_option="USER_ENTERED")


def sync_trade_agg_views(gc: gspread.Client, spreadsheet_id: str) -> None:
    """
    Read FullTradeAgg (row 1 = header), filter, refresh Done and In Progress tabs.

    Requires spreadsheet_id (same workbook as FullTradeAgg or wherever those tabs live).
    Tab names default to FullTradeAgg / FullTradeDoneTrades / FullTradeInProgress; set
    TRADE_AGG_* env vars to override.
    """
    sheet_agg, sheet_done, sheet_progress = _trade_agg_sheet_names()
    sh = _open_by_id(gc, spreadsheet_id)
    try:
        agg = sh.worksheet(sheet_agg)
    except gspread.WorksheetNotFound as e:
        raise SystemExit(
            f"Worksheet {sheet_agg!r} not found in spreadsheet {spreadsheet_id!r}."
        ) from e
    for name in (sheet_done, sheet_progress):
        try:
            sh.worksheet(name)
        except gspread.WorksheetNotFound as e:
            raise SystemExit(
                f"Worksheet {name!r} not found in spreadsheet {spreadsheet_id!r}."
            ) from e

    all_vals = agg.get_all_values()
    if not all_vals:
        raise SystemExit(f"{sheet_agg} is empty.")
    data_rows = all_vals[1:]

    done_rows = [r for r in data_rows if _is_done_row(r)]
    ip_rows = [r for r in data_rows if _is_in_progress_row(r)]

    dest_done = sh.worksheet(sheet_done)
    dest_ip = sh.worksheet(sheet_progress)

    _clear_from_row2(dest_done)
    _clear_from_row2(dest_ip)
    _write_abc_block(dest_done, done_rows)
    _write_abc_block(dest_ip, ip_rows)
    _apply_in_progress_formulas(dest_ip, len(ip_rows))
