"""Fincon Accounting parser, 120-day aged stock analyzer, and exporters."""

from __future__ import annotations

import csv
from dataclasses import dataclass
from datetime import date, timedelta
from pathlib import Path

import openpyxl  # Explicit import ensures PyInstaller bundles openpyxl reliably.
from openpyxl.styles import Font
import pandas as pd

ENCODINGS_TO_TRY = ("utf-8-sig", "cp1252", "latin1")

SALES_REQUIRED_COLUMNS = {
    "ITEM NUMBER",
    "DESCRIPTION",
    "REP",
    "DOCNO",
    "ACCNO",
    "DATE",
    "QUANTITY",
    "RETAIL",
}

STOCK_REQUIRED_COLUMNS = {"STOCKNO", "LPDATE"}
STOCK_OPTIONAL_COLUMNS = {"DESCRIP", "ITEMTYPE"}
STOCK_COLUMNS_TO_LOAD = STOCK_REQUIRED_COLUMNS | STOCK_OPTIONAL_COLUMNS
NON_STOCK_ITEM_TYPES = {"1", "2"}

OUTPUT_COLUMNS = [
    "week_start",
    "week_end",
    "week_label",
    "invoice_number",
    "item_number",
    "description",
    "sales_rep",
    "customer_info",
    "date_purchased",
    "date_sold",
    "days_in_store",
    "quantity",
    "sold_price",
]


class FinconFileError(Exception):
    """Raised when an input file is missing, unreadable, or has an unexpected format."""


@dataclass(frozen=True)
class AnalysisStats:
    """Summary counts from parsing and matching SALESAN and STOCK files."""

    total_sales_rows: int
    matched_stock_rows: int
    unmatched_rows: int
    non_stock_excluded_rows: int
    missing_purchase_date_rows: int
    returns_excluded_rows: int
    aged_sales_count: int
    weeks_count: int
    total_qty: float
    total_sold_price: float


@dataclass(frozen=True)
class WeeklyGroup:
    """One Monday-to-Sunday week containing aged stock sales."""

    week_start: date
    week_end: date
    week_label: str
    item_count: int
    total_qty: float
    total_sold_price: float
    rows: pd.DataFrame


@dataclass(frozen=True)
class AnalysisResult:
    """Complete result returned by the aged stock analysis pipeline."""

    dataframe: pd.DataFrame
    weekly_groups: list[WeeklyGroup]
    stats: AnalysisStats


def _clean_column_name(col: object) -> str:
    """Normalize header names, stripping whitespace and UTF-8/cp1252 BOM artifacts."""
    text = str(col).strip()
    for bom in ("\ufeff", "ï»¿"):
        if text.startswith(bom):
            text = text[len(bom) :].strip()
    return text.upper()


def _validate_readable_file(path: Path, label: str) -> None:
    """Ensure `path` exists, is a regular file, and is non-empty."""
    if not path.exists():
        raise FinconFileError(f"{label} file not found:\n{path}")
    if not path.is_file():
        raise FinconFileError(f"{label} path is not a file:\n{path}")
    try:
        if path.stat().st_size == 0:
            raise FinconFileError(f"{label} file is empty:\n{path.name}")
    except OSError as exc:
        raise FinconFileError(f"Cannot access {label} file '{path.name}': {exc}") from exc


def _find_header_row(
    path: Path,
    required_markers: set[str],
    expected_description: str,
    *,
    max_scan_rows: int = 100,
) -> tuple[str, int]:
    """Detect working encoding and the 0-based line index of the CSV header row."""
    last_decode_error: Exception | None = None
    for encoding in ENCODINGS_TO_TRY:
        try:
            with path.open("r", encoding=encoding, newline="") as handle:
                reader = csv.reader(handle)
                for idx, row in enumerate(reader):
                    if idx > max_scan_rows:
                        break
                    normalized = {_clean_column_name(cell) for cell in row}
                    if required_markers.issubset(normalized):
                        return encoding, idx
            raise FinconFileError(
                f"'{path.name}' does not look like {expected_description}.\n"
                f"Expected column(s): {', '.join(sorted(required_markers))}."
            )
        except UnicodeDecodeError as exc:
            last_decode_error = exc
            continue
        except csv.Error as exc:
            raise FinconFileError(f"Could not parse '{path.name}' as CSV: {exc}") from exc
        except OSError as exc:
            raise FinconFileError(f"Could not read '{path.name}': {exc}") from exc

    raise FinconFileError(
        f"Could not decode '{path.name}' with supported text encodings: {last_decode_error}"
    )


def _read_csv_with_fallback(path: Path, primary_encoding: str, **kwargs) -> pd.DataFrame:
    """Read CSV with `primary_encoding`, falling back safely if later lines need cp1252/latin1."""
    encodings = [primary_encoding] + [e for e in ENCODINGS_TO_TRY if e != primary_encoding]
    last_error: Exception | None = None
    for encoding in encodings:
        try:
            return pd.read_csv(path, encoding=encoding, dtype=str, keep_default_na=False, **kwargs)
        except UnicodeDecodeError as exc:
            last_error = exc
            continue
        except pd.errors.EmptyDataError as exc:
            raise FinconFileError(f"'{path.name}' contains no data rows.") from exc
        except pd.errors.ParserError as exc:
            raise FinconFileError(f"'{path.name}' has malformed CSV rows: {exc}") from exc
        except OSError as exc:
            raise FinconFileError(f"Could not read '{path.name}': {exc}") from exc
    raise FinconFileError(f"Could not decode '{path.name}': {last_error}")


def _normalize_and_validate_columns(
    df: pd.DataFrame,
    required_columns: set[str],
    filename: str,
    file_label: str,
) -> pd.DataFrame:
    """Clean column names, reject duplicates on needed columns, and check required headers."""
    cleaned = [_clean_column_name(col) for col in df.columns]
    df.columns = cleaned

    seen: set[str] = set()
    duplicates: list[str] = []
    for col in cleaned:
        if col in seen:
            duplicates.append(col)
        seen.add(col)

    relevant_dupes = sorted(set(duplicates) & (required_columns | STOCK_OPTIONAL_COLUMNS))
    if relevant_dupes:
        raise FinconFileError(
            f"'{filename}' contains duplicate column(s) after normalizing headers: "
            f"{', '.join(relevant_dupes)}"
        )

    missing = sorted(required_columns - set(cleaned))
    if missing:
        raise FinconFileError(
            f"'{filename}' is missing required {file_label} column(s): {', '.join(missing)}"
        )
    return df


def _parse_numeric_series(series: pd.Series) -> pd.Series:
    """Parse numeric strings cleanly, stripping whitespace and thousands commas."""
    cleaned = series.astype(str).str.strip().str.replace(",", "", regex=False)
    return pd.to_numeric(cleaned, errors="coerce").fillna(0.0)


def load_sales_data(path: Path) -> pd.DataFrame:
    """Load and clean Fincon SALESAN.TXT into a normalized DataFrame."""
    _validate_readable_file(path, "Sales Analysis (SALESAN.TXT)")
    encoding, header_idx = _find_header_row(
        path,
        {"ITEM NUMBER", "DOCNO", "DATE"},
        "a Fincon SALESAN.TXT export",
        max_scan_rows=100,
    )
    df = _read_csv_with_fallback(path, encoding, skiprows=header_idx)
    df = _normalize_and_validate_columns(df, SALES_REQUIRED_COLUMNS, path.name, "Sales Analysis")

    for col in ("ITEM NUMBER", "DESCRIPTION", "REP", "DOCNO", "ACCNO", "DATE", "QUANTITY", "RETAIL"):
        df[col] = df[col].astype(str).str.strip()

    item_upper = df["ITEM NUMBER"].str.upper()
    df = df[(item_upper != "") & (item_upper != "TOTALS:") & (df["DOCNO"] != "")].copy()
    if df.empty:
        raise FinconFileError(f"'{path.name}' contains no sales transaction rows.")

    df["sale_date"] = pd.to_datetime(df["DATE"], format="%d/%m/%Y", errors="coerce")
    df = df[df["sale_date"].notna()].copy()
    if df.empty:
        raise FinconFileError(
            f"'{path.name}' has no valid sale dates in DD/MM/YYYY format."
        )

    df["quantity"] = _parse_numeric_series(df["QUANTITY"])
    df["sold_price"] = _parse_numeric_series(df["RETAIL"])
    return df


def load_stock_data(path: Path) -> pd.DataFrame:
    """Load required columns from Fincon STOCK.TXT into a normalized DataFrame."""
    _validate_readable_file(path, "Stock Master (STOCK.TXT)")
    encoding, header_idx = _find_header_row(
        path,
        STOCK_REQUIRED_COLUMNS,
        "a Fincon STOCK.TXT export",
        max_scan_rows=20,
    )
    df = _read_csv_with_fallback(
        path,
        encoding,
        skiprows=header_idx,
        usecols=lambda col: _clean_column_name(col) in STOCK_COLUMNS_TO_LOAD,
    )
    df = _normalize_and_validate_columns(df, STOCK_REQUIRED_COLUMNS, path.name, "Stock")

    for col in df.columns:
        df[col] = df[col].astype(str).str.strip()

    df = df[df["STOCKNO"] != ""].drop_duplicates(subset=["STOCKNO"], keep="first").copy()
    if df.empty:
        raise FinconFileError(f"'{path.name}' contains no stock items.")

    df["purchase_date"] = pd.to_datetime(df["LPDATE"], format="%d/%m/%Y", errors="coerce")
    if "DESCRIP" not in df.columns:
        df["DESCRIP"] = ""
    if "ITEMTYPE" not in df.columns:
        df["ITEMTYPE"] = "0"

    return df


def _format_week_label(week_start: date, week_end: date) -> str:
    """Format Monday-to-Sunday range label for display and exports."""
    return f"Mon {week_start:%d %b %Y} - Sun {week_end:%d %b %Y}"


def _build_weekly_groups(result_df: pd.DataFrame) -> list[WeeklyGroup]:
    """Group sorted aged sales DataFrame into Monday-to-Sunday WeeklyGroup objects."""
    if result_df.empty:
        return []

    weekly_groups: list[WeeklyGroup] = []
    for week_start, group_df in result_df.groupby("week_start", sort=False):
        week_end = group_df["week_end"].iloc[0]
        weekly_groups.append(
            WeeklyGroup(
                week_start=week_start,
                week_end=week_end,
                week_label=group_df["week_label"].iloc[0],
                item_count=len(group_df),
                total_qty=float(group_df["quantity"].sum()),
                total_sold_price=round(float(group_df["sold_price"].sum()), 2),
                rows=group_df.reset_index(drop=True),
            )
        )
    return weekly_groups


def analyze_aged_stock(
    sales_df: pd.DataFrame,
    stock_df: pd.DataFrame,
    *,
    min_days: int = 120,
    include_returns: bool = False,
) -> AnalysisResult:
    """Join sales with stock purchase dates and group >`min_days` aged sales per Mon-Sun week."""
    if min_days < 1:
        raise ValueError("min_days must be at least 1.")

    total_sales_rows = len(sales_df)

    merged = sales_df.merge(
        stock_df[["STOCKNO", "DESCRIP", "purchase_date", "ITEMTYPE"]],
        left_on="ITEM NUMBER",
        right_on="STOCKNO",
        how="left",
    )

    matched_mask = merged["STOCKNO"].notna()
    matched_stock_rows = int(matched_mask.sum())
    unmatched_rows = total_sales_rows - matched_stock_rows

    non_stock_mask = matched_mask & merged["ITEMTYPE"].isin(NON_STOCK_ITEM_TYPES)
    non_stock_excluded_rows = int(non_stock_mask.sum())

    stock_item_mask = matched_mask & ~non_stock_mask
    missing_purchase_date_rows = int((stock_item_mask & merged["purchase_date"].isna()).sum())

    eligible = merged[stock_item_mask & merged["purchase_date"].notna()].copy()
    eligible["days_in_store"] = (eligible["sale_date"] - eligible["purchase_date"]).dt.days

    over_threshold = eligible[eligible["days_in_store"] > min_days].copy()

    if include_returns:
        returns_excluded_rows = 0
        filtered = over_threshold
    else:
        returns_excluded_rows = int((over_threshold["quantity"] <= 0).sum())
        filtered = over_threshold[over_threshold["quantity"] > 0].copy()

    if filtered.empty:
        empty_df = pd.DataFrame(columns=OUTPUT_COLUMNS)
        return AnalysisResult(
            dataframe=empty_df,
            weekly_groups=[],
            stats=AnalysisStats(
                total_sales_rows=total_sales_rows,
                matched_stock_rows=matched_stock_rows,
                unmatched_rows=unmatched_rows,
                non_stock_excluded_rows=non_stock_excluded_rows,
                missing_purchase_date_rows=missing_purchase_date_rows,
                returns_excluded_rows=returns_excluded_rows,
                aged_sales_count=0,
                weeks_count=0,
                total_qty=0.0,
                total_sold_price=0.0,
            ),
        )

    desc = filtered["DESCRIPTION"].where(filtered["DESCRIPTION"] != "", filtered["DESCRIP"])

    sale_dates = filtered["sale_date"]
    # Python/pandas weekday: Monday = 0 .. Sunday = 6
    week_starts = (sale_dates - pd.to_timedelta(sale_dates.dt.weekday, unit="D")).dt.date
    week_ends = week_starts.map(lambda d: d + timedelta(days=6))
    week_labels = [
        _format_week_label(ws, we) for ws, we in zip(week_starts, week_ends, strict=True)
    ]

    result_df = pd.DataFrame(
        {
            "week_start": week_starts,
            "week_end": week_ends,
            "week_label": week_labels,
            "invoice_number": filtered["DOCNO"].values,
            "item_number": filtered["ITEM NUMBER"].values,
            "description": desc.values,
            "sales_rep": filtered["REP"].values,
            "customer_info": filtered["ACCNO"].values,
            "date_purchased": filtered["purchase_date"].dt.date.values,
            "date_sold": sale_dates.dt.date.values,
            "days_in_store": filtered["days_in_store"].astype(int).values,
            "quantity": filtered["quantity"].astype(float).values,
            "sold_price": filtered["sold_price"].astype(float).round(2).values,
        }
    )

    result_df = result_df.sort_values(
        by=["week_start", "date_sold", "invoice_number", "item_number"],
        ascending=[False, False, True, True],
    ).reset_index(drop=True)

    weekly_groups = _build_weekly_groups(result_df)
    stats = AnalysisStats(
        total_sales_rows=total_sales_rows,
        matched_stock_rows=matched_stock_rows,
        unmatched_rows=unmatched_rows,
        non_stock_excluded_rows=non_stock_excluded_rows,
        missing_purchase_date_rows=missing_purchase_date_rows,
        returns_excluded_rows=returns_excluded_rows,
        aged_sales_count=len(result_df),
        weeks_count=len(weekly_groups),
        total_qty=float(result_df["quantity"].sum()),
        total_sold_price=round(float(result_df["sold_price"].sum()), 2),
    )
    return AnalysisResult(dataframe=result_df, weekly_groups=weekly_groups, stats=stats)


def filter_analysis_result(result: AnalysisResult, query: str) -> AnalysisResult:
    """Filter an AnalysisResult by search text and recompute weekly groups and KPI totals."""
    needle = query.strip().lower()
    if not needle or result.dataframe.empty:
        return result

    df = result.dataframe
    mask = (
        df["invoice_number"].str.lower().str.contains(needle, regex=False)
        | df["item_number"].str.lower().str.contains(needle, regex=False)
        | df["description"].str.lower().str.contains(needle, regex=False)
        | df["sales_rep"].str.lower().str.contains(needle, regex=False)
        | df["customer_info"].str.lower().str.contains(needle, regex=False)
    )
    filtered_df = df[mask].reset_index(drop=True)
    weekly_groups = _build_weekly_groups(filtered_df)

    stats = AnalysisStats(
        total_sales_rows=result.stats.total_sales_rows,
        matched_stock_rows=result.stats.matched_stock_rows,
        unmatched_rows=result.stats.unmatched_rows,
        non_stock_excluded_rows=result.stats.non_stock_excluded_rows,
        missing_purchase_date_rows=result.stats.missing_purchase_date_rows,
        returns_excluded_rows=result.stats.returns_excluded_rows,
        aged_sales_count=len(filtered_df),
        weeks_count=len(weekly_groups),
        total_qty=float(filtered_df["quantity"].sum()) if not filtered_df.empty else 0.0,
        total_sold_price=(
            round(float(filtered_df["sold_price"].sum()), 2) if not filtered_df.empty else 0.0
        ),
    )
    return AnalysisResult(dataframe=filtered_df, weekly_groups=weekly_groups, stats=stats)


def run_analysis(
    sales_path: Path,
    stock_path: Path,
    *,
    min_days: int = 120,
    include_returns: bool = False,
) -> AnalysisResult:
    """Load both Fincon files and run the aged stock analysis."""
    sales_df = load_sales_data(sales_path)
    stock_df = load_stock_data(stock_path)
    return analyze_aged_stock(
        sales_df,
        stock_df,
        min_days=min_days,
        include_returns=include_returns,
    )


def _prepare_export_dataframe(result: AnalysisResult, *, format_dates: bool = False) -> pd.DataFrame:
    """Rename internal columns to clean user-facing export headers."""
    export_df = result.dataframe[OUTPUT_COLUMNS[2:]].copy()
    if format_dates and not export_df.empty:
        export_df["date_purchased"] = export_df["date_purchased"].map(lambda d: d.strftime("%d/%m/%Y"))
        export_df["date_sold"] = export_df["date_sold"].map(lambda d: d.strftime("%d/%m/%Y"))

    return export_df.rename(
        columns={
            "week_label": "Week (Mon-Sun)",
            "invoice_number": "Invoice Number",
            "item_number": "Item Number",
            "description": "Description",
            "sales_rep": "Sales Rep",
            "customer_info": "Customer Info",
            "date_purchased": "Date Purchased",
            "date_sold": "Date Sold",
            "days_in_store": "Days in Store",
            "quantity": "Quantity",
            "sold_price": "Sold Price",
        }
    )


def export_to_csv(result: AnalysisResult, output_path: Path) -> None:
    """Export aged stock results to a CSV file."""
    export_df = _prepare_export_dataframe(result, format_dates=True)
    export_df.to_csv(output_path, index=False, encoding="utf-8-sig")


def _format_excel_sheet(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    date_headers: set[str],
    currency_headers: set[str],
    qty_headers: set[str],
    int_headers: set[str],
) -> None:
    """Apply number/date formats and auto-fit column widths on an openpyxl worksheet."""
    headers = {idx: cell.value for idx, cell in enumerate(ws[1], start=1)}
    for col_idx, header in headers.items():
        fmt = None
        if header in date_headers:
            fmt = "DD/MM/YYYY"
        elif header in currency_headers:
            fmt = "#,##0.00"
        elif header in qty_headers:
            fmt = "#,##0.##"
        elif header in int_headers:
            fmt = "#,##0"

        if fmt is not None:
            for row_idx in range(2, ws.max_row + 1):
                cell = ws.cell(row=row_idx, column=col_idx)
                if cell.value is not None:
                    cell.number_format = fmt

    for col_cells in ws.columns:
        max_len = 10
        for cell in col_cells:
            if cell.value is None:
                continue
            val_len = 12 if isinstance(cell.value, date) else len(str(cell.value))
            if val_len > max_len:
                max_len = val_len
        ws.column_dimensions[col_cells[0].column_letter].width = min(max_len + 4, 48)


def export_to_excel(result: AnalysisResult, output_path: Path) -> None:
    """Export aged stock results and a weekly summary sheet to Excel (.xlsx)."""
    export_df = _prepare_export_dataframe(result, format_dates=False)
    summary_columns = [
        "Week (Mon-Sun)",
        "Week Start (Monday)",
        "Week End (Sunday)",
        "Items Sold",
        "Total Quantity",
        "Total Sold Price",
    ]
    summary_rows = [
        {
            "Week (Mon-Sun)": g.week_label,
            "Week Start (Monday)": g.week_start,
            "Week End (Sunday)": g.week_end,
            "Items Sold": g.item_count,
            "Total Quantity": g.total_qty,
            "Total Sold Price": round(g.total_sold_price, 2),
        }
        for g in result.weekly_groups
    ]
    summary_df = pd.DataFrame(summary_rows, columns=summary_columns)

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        summary_df.to_excel(writer, sheet_name="Weekly Summary", index=False)
        export_df.to_excel(writer, sheet_name="Aged Stock Sales", index=False)

        summary_ws = writer.sheets["Weekly Summary"]
        if summary_rows:
            total_row_idx = summary_ws.max_row + 1
            bold_font = Font(bold=True)
            summary_ws.cell(row=total_row_idx, column=1, value="GRAND TOTAL").font = bold_font
            items_cell = summary_ws.cell(
                row=total_row_idx, column=4, value=result.stats.aged_sales_count
            )
            qty_cell = summary_ws.cell(row=total_row_idx, column=5, value=result.stats.total_qty)
            price_cell = summary_ws.cell(
                row=total_row_idx, column=6, value=round(result.stats.total_sold_price, 2)
            )
            for cell in (items_cell, qty_cell, price_cell):
                cell.font = bold_font

        _format_excel_sheet(
            summary_ws,
            date_headers={"Week Start (Monday)", "Week End (Sunday)"},
            currency_headers={"Total Sold Price"},
            qty_headers={"Total Quantity"},
            int_headers={"Items Sold"},
        )
        _format_excel_sheet(
            writer.sheets["Aged Stock Sales"],
            date_headers={"Date Purchased", "Date Sold"},
            currency_headers={"Sold Price"},
            qty_headers={"Quantity"},
            int_headers={"Days in Store"},
        )
