"""
Update the DailyValue worksheet: D2, new rows in A:B, U:V:W, and Z:AA:AB.

Reads portfolio total (user-supplied or from a cell), OptionTradeAgg!E1, Summary!F10,
writes today's date (US m/d/yyyy) and sets day-over-day formulas on W and AB.

CLI defaults for sheet/cell names can be set via env: ``DAILY_VALUE_SHEET``,
``DAILY_VALUE_OPTION_SHEET``, ``DAILY_VALUE_SUMMARY_SHEET``, ``DAILY_VALUE_OPTION_CELL``,
``DAILY_VALUE_SUMMARY_CELL`` (see ``etrade_sheets_sync daily-value --help``).
"""

from __future__ import annotations

from datetime import date
from typing import Optional, Tuple

import gspread
from gspread.utils import ValueRenderOption

# Default tab / cell names (override via CLI)
DEFAULT_DAILY_SHEET = "DailyValue"
DEFAULT_OPTION_SHEET = "OptionTradeAgg"
DEFAULT_SUMMARY_SHEET = "Summary"
DEFAULT_OPTION_VALUE_CELL = "E1"
DEFAULT_SUMMARY_VALUE_CELL = "F10"


def _open_by_id(gc: gspread.Client, spreadsheet_id: str):
    return gc.open_by_key(spreadsheet_id)


def _next_row_after_column(worksheet: gspread.Worksheet, col_1based: int) -> int:
    """First row index below existing values in this column (1-based)."""
    vals = worksheet.col_values(col_1based)
    return len(vals) + 1


def _float_from_cell(v) -> float:
    if v is None or (isinstance(v, str) and not str(v).strip()):
        raise ValueError("empty or missing cell value")
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).replace(",", "").replace("$", "").strip()
    return float(s)


def _read_calculated_number(worksheet: gspread.Worksheet, a1: str) -> float:
    """Read the evaluated numeric result of a cell (including when F10 is a formula).

    Uses UNFORMATTED_VALUE so we match what Sheets stores as the computed number, not a
    formatted string that can parse incorrectly.
    """
    cell = worksheet.acell(a1, value_render_option=ValueRenderOption.unformatted)
    if cell.numeric_value is not None:
        return float(cell.numeric_value)
    if cell.value is None or (isinstance(cell.value, str) and not str(cell.value).strip()):
        raise ValueError(f"empty cell {a1!r}")
    return _float_from_cell(cell.value)


def _parse_sheet_cell(a1: str) -> Tuple[str, str]:
    """'Summary!F10' -> ('Summary', 'F10')."""
    s = a1.strip()
    if "!" in s:
        name, cell = s.split("!", 1)
        return name.strip().strip("'"), cell.strip()
    raise ValueError(f"Expected SheetName!Cell, got: {a1!r}")


def _read_cell(spreadsheet: gspread.Spreadsheet, a1: str):
    sh_name, cell = _parse_sheet_cell(a1)
    ws = spreadsheet.worksheet(sh_name)
    return ws.acell(cell).value


def format_us_date(d: date) -> str:
    """e.g. 3/21/2026 (no leading zeros on month/day)."""
    return f"{d.month}/{d.day}/{d.year}"


def parse_portfolio_value_arg(raw: str) -> float:
    return _float_from_cell(raw)


def run_daily_value_update(
    gc: gspread.Client,
    spreadsheet_id: str,
    *,
    portfolio_value: Optional[float] = None,
    portfolio_cell: Optional[str] = None,
    daily_sheet_name: str = DEFAULT_DAILY_SHEET,
    option_sheet_name: str = DEFAULT_OPTION_SHEET,
    summary_sheet_name: str = DEFAULT_SUMMARY_SHEET,
    option_value_cell: str = DEFAULT_OPTION_VALUE_CELL,
    summary_value_cell: str = DEFAULT_SUMMARY_VALUE_CELL,
    as_of: Optional[date] = None,
    dry_run: bool = False,
) -> None:
    """
    - Set DailyValue!D2 to today's portfolio value.
    - Append one row to A:B (date, portfolio value).
    - Append U:V:W — V from OptionTradeAgg E1, W = V_row - V_prev.
    - Append Z:AA:AB — AA from Summary F10, AB = AA_row - AA_prev.
    """
    d = as_of or date.today()
    date_str = format_us_date(d)

    sh = _open_by_id(gc, spreadsheet_id)
    daily = sh.worksheet(daily_sheet_name)
    opt_ws = sh.worksheet(option_sheet_name)
    sum_ws = sh.worksheet(summary_sheet_name)

    if portfolio_value is not None:
        pv = float(portfolio_value)
    elif portfolio_cell:
        raw = _read_cell(sh, portfolio_cell)
        pv = _float_from_cell(raw)
    else:
        raise SystemExit(
            "Provide portfolio total: --portfolio-value NUMBER "
            "or --portfolio-cell 'SheetName!A1' (e.g. where total lives)."
        )

    opt_v = _read_calculated_number(opt_ws, option_value_cell)
    sum_aa = _read_calculated_number(sum_ws, summary_value_cell)

    r_a = _next_row_after_column(daily, 1)
    r_u = _next_row_after_column(daily, 21)
    r_z = _next_row_after_column(daily, 26)

    w_formula = f"=V{r_u}-V{r_u - 1}" if r_u > 1 else ""
    ab_formula = f"=AA{r_z}-AA{r_z - 1}" if r_z > 1 else ""

    if dry_run:
        print(f"[dry-run] Date: {date_str}")
        print(f"[dry-run] D2 and column B value: {pv:,.2f}")
        print(f"[dry-run] OptionTradeAgg {option_value_cell}: {opt_v:,.2f}")
        print(f"[dry-run] Summary {summary_value_cell}: {sum_aa:,.2f}")
        print(f"[dry-run] Append A:B row {r_a}: {date_str} | {pv}")
        print(f"[dry-run] Append U:V:W row {r_u}: {date_str} | {opt_v} | {w_formula or '(no W formula; first row)'}")
        print(f"[dry-run] Append Z:AA:AB row {r_z}: {date_str} | {sum_aa} | {ab_formula or '(no AB formula; first row)'}")
        return

    updates: list[dict] = [
        {"range": "D2", "values": [[pv]]},
        {"range": f"A{r_a}:B{r_a}", "values": [[date_str, pv]]},
        {"range": f"U{r_u}:V{r_u}", "values": [[date_str, opt_v]]},
        {"range": f"Z{r_z}:AA{r_z}", "values": [[date_str, sum_aa]]},
    ]
    if w_formula:
        updates.append({"range": f"W{r_u}", "values": [[w_formula]]})
    if ab_formula:
        updates.append({"range": f"AB{r_z}", "values": [[ab_formula]]})

    daily.batch_update(updates, value_input_option="USER_ENTERED")
