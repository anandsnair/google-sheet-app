"""Google Sheets helpers shared by CSV upload and E*TRADE API sync."""

from __future__ import annotations

import os
import time
from typing import Dict, Optional, Tuple

import gspread
import pandas as pd
from gspread_dataframe import get_as_dataframe, set_with_dataframe


def sort_dataframe_by_transaction_date(
    df: pd.DataFrame,
    *,
    ascending: bool = True,
    date_column: str = "TransactionDate",
) -> pd.DataFrame:
    """Sort rows by parsed transaction date (M/D/YY style strings). Unparseable last."""
    if df.empty or date_column not in df.columns:
        return df
    work = df.copy()
    try:
        parsed = pd.to_datetime(work[date_column], errors="coerce", format="mixed")
    except TypeError:
        # pandas < 2.0 has no format="mixed"
        parsed = pd.to_datetime(work[date_column], errors="coerce")
    return (
        work.assign(_dtsort=parsed)
        .sort_values("_dtsort", ascending=ascending, na_position="last", kind="mergesort")
        .drop(columns=["_dtsort"])
    )


def parse_spreadsheet_id(raw: Optional[str]) -> Optional[str]:
    """Accept raw ID or a full docs.google.com spreadsheet URL."""
    if not raw or not str(raw).strip():
        return None
    s = str(raw).strip()
    if "/d/" in s:
        part = s.split("/d/", 1)[1]
        return part.split("/")[0].split("?")[0]
    return s


def _open_spreadsheet(gc: gspread.Client, title: str, spreadsheet_id: Optional[str]):
    if spreadsheet_id:
        return gc.open_by_key(spreadsheet_id)
    return gc.open(title)


def delete_rows_below_header(worksheet) -> int:
    """Delete every row after row 1 so only the header row remains.

    Uses the sheet's populated range from ``get_all_values()`` (rows 2..n). Returns the
    number of data rows removed (0 if the tab was empty or header-only).
    """
    vals = worksheet.get_all_values()
    n = len(vals)
    if n <= 1:
        return 0
    worksheet.delete_rows(2, n)
    return n - 1


def read_worksheet_as_dataframe(worksheet, *, evaluate_formulas: bool = True) -> pd.DataFrame:
    """Load tab contents with row 1 as column headers (strip header names)."""
    df = get_as_dataframe(
        worksheet,
        evaluate_formulas=evaluate_formulas,
        header=0,
        dtype=str,
    )
    if df.empty and len(df.columns) == 0:
        return df
    df = df.copy()
    df.columns = [str(c).strip() for c in df.columns]
    return df


def filter_rows_by_security_type(
    df: pd.DataFrame,
    security_type: str,
    *,
    column: str = "SecurityType",
) -> pd.DataFrame:
    """Keep rows whose SecurityType matches (after strip)."""
    if column not in df.columns:
        raise ValueError(
            f"Missing column {column!r}. Available columns: {list(df.columns)}"
        )
    want = security_type.strip()
    col = df[column].fillna("").astype(str).str.strip()
    return df.loc[col == want].copy()


# After import lands on a staging tab (e.g. Temp Sheet), copy by SecurityType into dedicated tabs.
DEFAULT_SECURITY_TYPE_FANOUT: Tuple[Tuple[str, str], ...] = (
    ("EQ", "FullImportTrades"),
    ("OPTN", "OptionTrades"),
)


def fanout_routes_from_env() -> Tuple[Tuple[str, str], ...]:
    """Optional env ``FANOUT_SECURITY_ROUTES``: ``EQ:FullImportTrades,OPTN:OptionTrades`` (comma-separated)."""
    raw = os.environ.get("FANOUT_SECURITY_ROUTES", "").strip()
    if not raw:
        return DEFAULT_SECURITY_TYPE_FANOUT
    pairs: list[Tuple[str, str]] = []
    for seg in raw.split(","):
        seg = seg.strip()
        if ":" not in seg:
            continue
        st, dest = seg.split(":", 1)
        st, dest = st.strip(), dest.strip()
        if st and dest:
            pairs.append((st, dest))
    return tuple(pairs) if pairs else DEFAULT_SECURITY_TYPE_FANOUT


def fan_out_security_types_from_worksheet(
    gc: gspread.Client,
    spreadsheet_title: str,
    *,
    from_worksheet_name: str,
    spreadsheet_id: Optional[str] = None,
    routes: Optional[Tuple[Tuple[str, str], ...]] = None,
) -> Dict[str, int]:
    """Read *from* tab once; for each (SecurityType, dest tab) append matching rows at sheet bottom.

    Rows are sorted by TransactionDate. Returns destination worksheet title → rows appended.

    If ``routes`` is omitted, uses :func:`fanout_routes_from_env` (see ``FANOUT_SECURITY_ROUTES``).
    """
    if routes is None:
        routes = fanout_routes_from_env()
    from_name = from_worksheet_name.strip()
    if not from_name:
        raise ValueError("from_worksheet_name must be non-empty")

    spreadsheet = _open_spreadsheet(gc, spreadsheet_title, spreadsheet_id)
    for _, dest in routes:
        spreadsheet.worksheet(dest.strip())

    src = spreadsheet.worksheet(from_name)
    df = read_worksheet_as_dataframe(src)
    if not df.empty:
        df = df.dropna(how="all")
    if df.empty:
        return {dest: 0 for _, dest in routes}

    counts: Dict[str, int] = {}
    for stype, dest in routes:
        dest = dest.strip()
        sub = filter_rows_by_security_type(df, stype)
        sub = sort_dataframe_by_transaction_date(sub)
        sub = sub.fillna("")
        n = len(sub)
        if n == 0:
            counts[dest] = 0
            continue
        append_dataframe(
            gc,
            spreadsheet_title,
            0,
            sub.astype(str),
            spreadsheet_id=spreadsheet_id,
            worksheet_name=dest,
            include_column_header=False,
        )
        counts[dest] = n
    return counts


def copy_security_type_rows_between_worksheets(
    gc: gspread.Client,
    spreadsheet_title: str,
    *,
    from_worksheet_name: str,
    to_worksheet_name: str,
    spreadsheet_id: Optional[str] = None,
    security_type: str = "EQ",
    dry_run: bool = False,
) -> int:
    """Read *from* tab, keep rows with SecurityType match, sort by date, prepend to *to* tab.

    Same prepend semantics as imports: new rows at row 2, existing row-1 headers unchanged.
    Returns the number of data rows prepended (0 if none).
    """
    from_name = from_worksheet_name.strip()
    to_name = to_worksheet_name.strip()
    if not from_name or not to_name:
        raise ValueError("from_worksheet_name and to_worksheet_name must be non-empty")

    spreadsheet = _open_spreadsheet(gc, spreadsheet_title, spreadsheet_id)
    src = spreadsheet.worksheet(from_name)
    _ = spreadsheet.worksheet(to_name)  # validate destination exists before heavy read

    df = read_worksheet_as_dataframe(src)
    # Drop all-empty data lines (common at end of sheet)
    if not df.empty:
        df = df.dropna(how="all")
    if df.empty:
        return 0

    df = filter_rows_by_security_type(df, security_type)
    df = sort_dataframe_by_transaction_date(df)
    df = df.fillna("")
    n = len(df)
    if n == 0:
        return 0

    if dry_run:
        return n

    prepend_dataframe(
        gc,
        spreadsheet_title,
        0,
        df.astype(str),
        spreadsheet_id=spreadsheet_id,
        worksheet_name=to_name,
        include_column_header=False,
    )
    return n


def _get_worksheet(spreadsheet, worksheet_index: int, worksheet_name: Optional[str]):
    if worksheet_name is not None and str(worksheet_name).strip() != "":
        return spreadsheet.worksheet(str(worksheet_name).strip())
    return spreadsheet.get_worksheet(worksheet_index)


def _next_row_for_append(worksheet) -> int:
    """1-based row where the next block of data should start (first row below existing content)."""
    values = worksheet.get_all_values()
    if not values:
        return 1
    last_non_empty = 0
    for i, row in enumerate(values, start=1):
        if any((c or "").strip() != "" for c in row):
            last_non_empty = i
    return last_non_empty + 1 if last_non_empty else 1


def append_dataframe(
    gc: gspread.Client,
    spreadsheet_title: str,
    worksheet_index: int,
    df: pd.DataFrame,
    *,
    spreadsheet_id: Optional[str] = None,
    worksheet_name: Optional[str] = None,
    include_column_header: bool = False,
) -> None:
    """Write the dataframe starting on the first row after the last used row in the tab.

    Does not insert rows at the top; new data is stacked at the bottom. Use when row 1
    already has headers and existing history should stay above new rows.
    """
    n = len(df)
    if n == 0:
        return

    spreadsheet = _open_spreadsheet(gc, spreadsheet_title, spreadsheet_id)
    worksheet = _get_worksheet(spreadsheet, worksheet_index, worksheet_name)
    start_row = _next_row_for_append(worksheet)

    set_with_dataframe(
        worksheet,
        df,
        row=start_row,
        include_column_header=include_column_header,
        resize=False,
    )


def prepend_dataframe(
    gc: gspread.Client,
    spreadsheet_title: str,
    worksheet_index: int,
    df: pd.DataFrame,
    *,
    spreadsheet_id: Optional[str] = None,
    worksheet_name: Optional[str] = None,
    include_column_header: bool = False,
    pause_seconds: float = 2.0,
) -> None:
    """Insert blank rows at row 2, then write the dataframe (prepend batch).

    Use include_column_header=False when row 1 of the sheet already has headers
    (typical for repeated imports).
    """
    n = len(df)
    if n == 0:
        return

    spreadsheet = _open_spreadsheet(gc, spreadsheet_title, spreadsheet_id)
    worksheet = _get_worksheet(spreadsheet, worksheet_index, worksheet_name)
    num_block_rows = n + (1 if include_column_header else 0)
    width = worksheet.col_count
    empty_rows = [["" for _ in range(width)] for _ in range(num_block_rows)]

    worksheet.insert_rows(empty_rows, row=2)
    time.sleep(pause_seconds)

    worksheet = _get_worksheet(
        _open_spreadsheet(gc, spreadsheet_title, spreadsheet_id),
        worksheet_index,
        worksheet_name,
    )
    set_with_dataframe(
        worksheet,
        df,
        row=2,
        include_column_header=include_column_header,
        resize=False,
    )


def replace_worksheet_with_dataframe(
    gc: gspread.Client,
    spreadsheet_title: str,
    worksheet_index: int,
    df: pd.DataFrame,
    *,
    spreadsheet_id: Optional[str] = None,
    worksheet_name: Optional[str] = None,
) -> None:
    """Clear the worksheet and write the dataframe starting at A1 (full replace)."""
    spreadsheet = _open_spreadsheet(gc, spreadsheet_title, spreadsheet_id)
    worksheet = _get_worksheet(spreadsheet, worksheet_index, worksheet_name)
    worksheet.clear()
    set_with_dataframe(
        worksheet,
        df,
        row=1,
        include_column_header=True,
        resize=False,
    )
