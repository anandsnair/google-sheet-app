"""
Convert E*TRADE new Excel transaction export (.xlsx) to legacy column layout.

Legacy columns (matches classic CSV / sheet layout):
  TransactionDate, TransactionType, SecurityType, Symbol, Quantity, Amount,
  Price, Commission, Description

New Excel columns (typical):
  Activity/Trade Date, Transaction Date, Settlement Date, Activity Type,
  Description, Symbol, Cusip, Quantity #, Price $, Amount $, Commission, ...

The historic ``etrade_new_to_old_format.py`` script used SecurityType ``OPTN`` with an
empty Symbol for cash-like rows (adjustments, interest). That is awkward in Sheets.
By default this module uses empty SecurityType/Symbol for those rows; set environment
``ETRADE_LEGACY_OPTN=1`` to match the old script exactly.
"""

from __future__ import annotations

import os
import re
import warnings
from pathlib import Path
from typing import Any, Optional, Tuple

warnings.filterwarnings("ignore", message="Workbook contains no default style", module="openpyxl")

try:
    import openpyxl
except ImportError as e:
    raise ImportError(
        "Converting .xlsx requires openpyxl. Install: pip install openpyxl"
    ) from e

LEGACY_COLUMNS = [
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

_MAX_HEADER_SCAN_ROWS = 250


def _legacy_optn_for_cash() -> bool:
    return os.environ.get("ETRADE_LEGACY_OPTN", "").strip() in ("1", "true", "yes")


def build_occ_symbol(underlying: str, expiry_yy_mm_dd: str, put_or_call: str, strike: float) -> str:
    root = (underlying.strip().upper() + "------")[:6].replace(" ", "-")
    parts = expiry_yy_mm_dd.strip().split("/")
    if len(parts) != 3:
        return ""
    mm, dd, yy = parts[0], parts[1], parts[2]
    if len(yy) == 2:
        date_str = yy + mm + dd
    else:
        date_str = yy[-2:] + mm + dd
    type_char = "P" if put_or_call.upper().startswith("PUT") else "C"
    strike_int = int(round(strike * 1000))
    strike_str = str(strike_int).zfill(8)
    return f"{root}{date_str}{type_char}{strike_str}"


def parse_option_from_description(description: str) -> Optional[str]:
    """Parse OCC-style option symbol from description (PUT/CALL line)."""
    if not description:
        return None
    s = description.strip()
    # Primary: line starts with PUT/CALL (flexible spacing, M/D/YY dates)
    m = re.match(
        r"^\s*(PUT|CALL)\s+([A-Z0-9]+)\s+(\d{1,2}/\d{1,2}/\d{2,4})\s+([\d.]+)",
        s,
        re.IGNORECASE,
    )
    if not m:
        # Embedded in longer text
        m = re.search(
            r"(PUT|CALL)\s+([A-Z0-9]+)\s+(\d{1,2}/\d{1,2}/\d{2,4})\s+([\d.]+)",
            s,
            re.IGNORECASE,
        )
    if not m:
        return None
    put_or_call, underlying, expiry, strike_str = m.groups()
    try:
        strike = float(strike_str)
    except ValueError:
        return None
    return build_occ_symbol(underlying, expiry, put_or_call, strike)


def normalize_date(d: str) -> str:
    if not d:
        return ""
    s = str(d).strip()
    if re.match(r"^\d{1,2}/\d{1,2}/\d{2}$", s):
        return s
    if re.match(r"^\d{2}/\d{2}/\d{2}$", s):
        parts = s.split("/")
        return f"{int(parts[0])}/{int(parts[1])}/{parts[2]}"
    return s


def map_activity_type(activity_type: str) -> str:
    if not activity_type:
        return ""
    t = activity_type.strip()
    if "Sold Short" in t or t == "Sold Short":
        return "Sold"
    if t in ("Sold", "Bought", "Buy", "Sell"):
        return "Sold" if t in ("Sold", "Sell") else "Bought"
    return t


def _row_to_str_list(row: tuple) -> list[str]:
    return [str(c).strip() if c is not None else "" for c in (row or [])]


def _find_header_row(ws) -> Tuple[Optional[int], dict[str, int]]:
    """Return (1-based header row index, column name -> index) or (None, {})."""
    col_index: dict[str, int] = {}
    for row_idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
        row_list = _row_to_str_list(row)
        if "Activity/Trade Date" in row_list or (
            "Transaction Date" in row_list and "Activity Type" in row_list
        ):
            for i, h in enumerate(row_list):
                if h:
                    col_index[h] = i
            return row_idx, col_index
        if row_idx > _MAX_HEADER_SCAN_ROWS:
            break
    return None, {}


def _open_sheet_with_header(path: Path):
    """Return (workbook, worksheet, header_row_idx, col_index)."""
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        header_row_idx, col_index = _find_header_row(ws)
        if header_row_idx is not None and col_index:
            return wb, ws, header_row_idx, col_index
    wb.close()
    raise ValueError(
        "Could not find a header row (Activity/Trade Date / Transaction Date) "
        f"in sheets {wb.sheetnames!r}. Is this an E*TRADE transaction export .xlsx?"
    )


def xlsx_to_legacy_records(
    path: Path,
    *,
    legacy_optn_for_cash: Optional[bool] = None,
) -> list[dict[str, str]]:
    """Read a DownloadTxnHistory .xlsx and return rows as legacy-style dicts."""
    path = path.resolve()
    if not path.exists():
        raise FileNotFoundError(path)

    if legacy_optn_for_cash is None:
        legacy_optn_for_cash = _legacy_optn_for_cash()

    wb, ws, header_row_idx, col_index = _open_sheet_with_header(path)

    def get(row_list: list, key: str) -> Any:
        idx = col_index.get(key)
        if idx is None or idx >= len(row_list):
            return None
        v = row_list[idx]
        if v is None or (isinstance(v, str) and v.strip() in ("", "--")):
            return None
        return v

    records: list[dict[str, str]] = []

    for row in ws.iter_rows(min_row=header_row_idx + 1, values_only=True):
        row = list(row or [])
        if not any(x is not None and str(x).strip() for x in row):
            continue
        activity_date = get(row, "Activity/Trade Date") or get(row, "Transaction Date")
        if activity_date is None:
            continue
        if str(activity_date).strip().lower().startswith("total"):
            continue
        activity_type = get(row, "Activity Type")
        desc = get(row, "Description")
        symbol = get(row, "Symbol")
        qty = get(row, "Quantity #")
        amount = get(row, "Amount $")
        price = get(row, "Price $")
        commission = get(row, "Commission")

        if activity_type is None and desc is None and symbol is None:
            continue

        trans_date = normalize_date(str(activity_date))
        trans_type = map_activity_type(str(activity_type or ""))
        desc_str = str(desc).strip() if desc is not None else ""

        occ_sym = parse_option_from_description(desc_str) if desc_str else None
        if occ_sym:
            security_type = "OPTN"
            sym_cell = occ_sym
        elif symbol and str(symbol).strip() and str(symbol).strip() != "--":
            security_type = "EQ"
            sym_cell = str(symbol).strip()
        elif legacy_optn_for_cash:
            security_type = "OPTN"
            sym_cell = occ_sym or ""
        else:
            security_type = ""
            sym_cell = ""

        qty_val: Any = ""
        if qty is not None and isinstance(qty, (int, float)):
            try:
                qty_val = int(qty) if qty == int(qty) else qty
            except (ValueError, TypeError):
                qty_val = qty
        else:
            qty_val = ""

        amount_str = f"{amount:.2f}" if amount is not None and isinstance(amount, (int, float)) else ""
        price_str = f"{price:.2f}" if price is not None and isinstance(price, (int, float)) else ""
        comm_str = f"{commission:.2f}" if commission is not None and isinstance(commission, (int, float)) else "0"

        records.append(
            {
                "TransactionDate": trans_date,
                "TransactionType": trans_type,
                "SecurityType": security_type,
                "Symbol": str(sym_cell),
                "Quantity": str(qty_val),
                "Amount": amount_str,
                "Price": price_str,
                "Commission": comm_str,
                "Description": desc_str,
            }
        )

    wb.close()
    return records


def xlsx_to_legacy_dataframe(path: Path):
    """Return a pandas DataFrame (str dtype) in legacy column order."""
    import pandas as pd

    rows = xlsx_to_legacy_records(path)
    if not rows:
        return pd.DataFrame(columns=LEGACY_COLUMNS)
    return pd.DataFrame(rows, columns=LEGACY_COLUMNS).astype(str)
