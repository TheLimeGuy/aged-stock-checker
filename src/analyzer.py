"""Fincon Accounting parser, 120-day aged stock analyzer, and exporters."""

from __future__ import annotations

import csv
from dataclasses import dataclass
from datetime import date, timedelta
from pathlib import Path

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
STOCK_OPTIONAL_COLUMNS = {"DESCRIP", "FIRSTACQ", "ITEMTYPE"}
STOCK_COLUMNS_TO_LOAD = STOCK_REQUIRED_COLUMNS | STOCK_OPTIONAL_COLUMNS


class FinconFileError(Exception):
    """Raised when an input file is missing, unreadable, or has an unexpected format."""


@dataclass(frozen=True)
class AnalysisStats:
    """Summary counts from parsing and matching SALESAN and STOCK files."""

    total_sales_rows: int
    matched_stock_rows: int
    unmatched_rows: int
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


def _find_sales_header(path: Path) -> tuple[str, int]:
    """Detect working encoding and the 0-based line index of the SALESAN header row."""
    last_decode_error: Exception | None = None
    for encoding in ENCODINGS_TO_TRY:
        try:
            with path.open("r", encoding=encoding, newline="") as handle:
                reader = csv.reader(handle)
                for idx, row in enumerate(reader):
                    if idx > 100:
                        break
                    normalized = {cell.strip().upper() for cell in row}
                    if {"ITEM NUMBER", "DOCNO", "DATE"}.issubset(normalized):
                        return encoding, idx
            # Encoding succeeded cleanly, but header wasn't found
            raise FinconFileError(
                f"'{path.name}' does not look like a Fincon SALESAN.TXT export.\n"
                "Expected a header row containing ITEM NUMBER, DOCNO, and DATE."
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


def _find_stock_encoding(path: Path) -> str:
    """Detect working encoding for STOCK.TXT and validate its required columns."""
    last_decode_error: Exception | None = None
    for encoding in ENCODINGS_TO_TRY:
        try:
            with path.open("r", encoding=encoding, newline="") as handle:
                reader = csv.reader(handle)
                header = next(reader, None)
            if not header:
                raise FinconFileError(f"'{path.name}' has no header row.")
            normalized = {col.strip().upper() for col in header}
            missing = sorted(STOCK_REQUIRED_COLUMNS - normalized)
            if missing:
                raise FinconFileError(
                    f"'{path.name}' does not look like a Fincon STOCK.TXT export.\n"
                    f"Missing required column(s): {', '.join(missing)}"
                )
            return encoding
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


def load_sales_data(path: Path) -> pd.DataFrame:
    """Load and clean Fincon SALESAN.TXT into a normalized DataFrame."""
    _validate_readable_file(path, "Sales Analysis (SALESAN.TXT)")
    encoding, header_idx = _find_sales_header(path)
    df = _read_csv_with_fallback(path, encoding, skiprows=header_idx)
    df.columns = [str(col).strip().upper() for col in df.columns]

    missing = sorted(SALES_REQUIRED_COLUMNS - set(df.columns))
    if missing:
        raise FinconFileError(
            f"'{path.name}' is missing required Sales Analysis column(s): {', '.join(missing)}"
        )

    for col in ("ITEM NUMBER", "DESCRIPTION", "REP", "DOCNO", "ACCNO", "DATE", "QUANTITY", "RETAIL"):
        df[col] = df[col].astype(str).str.strip()

    # Drop Fincon per-item and report-level TOTALS rows and blank lines
    item_upper = df["ITEM NUMBER"].str.upper()
    df = df[(item_upper != "") & (item_upper != "TOTALS:") & (df["DOCNO"] != "")].copy()

    df["sale_date"] = pd.to_datetime(df["DATE"], format="%d/%m/%Y", errors="coerce")
    df = df[df["sale_date"].notna()].copy()

    df["quantity"] = pd.to_numeric(df["QUANTITY"], errors="coerce").fillna(0.0)
    df["sold_price"] = pd.to_numeric(df["RETAIL"], errors="coerce").fillna(0.0)
    return df


def load_stock_data(path: Path) -> pd.DataFrame:
    """Load required columns from Fincon STOCK.TXT into a normalized DataFrame."""
    _validate_readable_file(path, "Stock Master (STOCK.TXT)")
    encoding = _find_stock_encoding(path)
    df = _read_csv_with_fallback(
        path,
        encoding,
        usecols=lambda col: str(col).strip().upper() in STOCK_COLUMNS_TO_LOAD,
    )
    df.columns = [str(col).strip().upper() for col in df.columns]

    missing = sorted(STOCK_REQUIRED_COLUMNS - set(df.columns))
    if missing:
        raise FinconFileError(
            f"'{path.name}' is missing required Stock column(s): {', '.join(missing)}"
        )

    for col in df.columns:
        df[col] = df[col].astype(str).str.strip()

    df = df[df["STOCKNO"] != ""].drop_duplicates(subset=["STOCKNO"], keep="first").copy()
    df["purchase_date"] = pd.to_datetime(df["LPDATE"], format="%d/%m/%Y", errors="coerce")
    if "FIRSTACQ" in df.columns:
        df["first_acquired_date"] = pd.to_datetime(
            df["FIRSTACQ"], format="%d/%m/%Y", errors="coerce"
        )
    else:
        df["first_acquired_date"] = pd.NaT

    if "DESCRIP" not in df.columns:
        df["DESCRIP"] = ""
    if "ITEMTYPE" not in df.columns:
        df["ITEMTYPE"] = "0"

    return df


def _format_week_label(week_start: date, week_end: date) -> str:
    """Format Monday-to-Sunday range label for display and exports."""
    return f"Mon {week_start:%d %b %Y} - Sun {week_end:%d %b %Y}"


def analyze_aged_stock(
    sales_df: pd.DataFrame,
    stock_df: pd.DataFrame,
    *,
    min_days: int = 120,
    include_returns: bool = False,
) -> AnalysisResult:
    """Join sales with stock purchase dates and group >`min_days` aged sales per Mon-Sun week."""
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

    has_purchase_date = matched_mask & merged["purchase_date"].notna()
    missing_purchase_date_rows = int((matched_mask & merged["purchase_date"].isna()).sum())

    aged_candidates = merged[has_purchase_date].copy()
    aged_candidates["days_in_store"] = (
        aged_candidates["sale_date"] - aged_candidates["purchase_date"]
    ).dt.days

    over_threshold = aged_candidates[aged_candidates["days_in_store"] > min_days].copy()

    if include_returns:
        returns_excluded_rows = 0
        filtered = over_threshold
    else:
        returns_excluded_rows = int((over_threshold["quantity"] <= 0).sum())
        filtered = over_threshold[over_threshold["quantity"] > 0].copy()

    if filtered.empty:
        empty_df = pd.DataFrame(
            columns=[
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
        )
        return AnalysisResult(
            dataframe=empty_df,
            weekly_groups=[],
            stats=AnalysisStats(
                total_sales_rows=total_sales_rows,
                matched_stock_rows=matched_stock_rows,
                unmatched_rows=unmatched_rows,
                missing_purchase_date_rows=missing_purchase_date_rows,
                returns_excluded_rows=returns_excluded_rows,
                aged_sales_count=0,
                weeks_count=0,
                total_qty=0.0,
                total_sold_price=0.0,
            ),
        )

    # Fallback description from STOCK.TXT if SALESAN description is blank
    desc = filtered["DESCRIPTION"].where(filtered["DESCRIPTION"] != "", filtered["DESCRIP"])

    # Monday = 0 .. Sunday = 6
    sale_dates = filtered["sale_date"]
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
            "sold_price": filtered["sold_price"].astype(float).values,
        }
    )

    result_df = result_df.sort_values(
        by=["week_start", "date_sold", "invoice_number", "item_number"],
        ascending=[False, False, True, True],
    ).reset_index(drop=True)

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
                total_sold_price=float(group_df["sold_price"].sum()),
                rows=group_df.reset_index(drop=True),
            )
        )

    stats = AnalysisStats(
        total_sales_rows=total_sales_rows,
        matched_stock_rows=matched_stock_rows,
        unmatched_rows=unmatched_rows,
        missing_purchase_date_rows=missing_purchase_date_rows,
        returns_excluded_rows=returns_excluded_rows,
        aged_sales_count=len(result_df),
        weeks_count=len(weekly_groups),
        total_qty=float(result_df["quantity"].sum()),
        total_sold_price=float(result_df["sold_price"].sum()),
    )

    return AnalysisResult(dataframe=result_df, weekly_groups=weekly_groups, stats=stats)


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


def _prepare_export_dataframe(result: AnalysisResult) -> pd.DataFrame:
    """Rename internal columns to clean user-facing export headers."""
    export_df = result.dataframe.copy()
    return export_df[
        [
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
    ].rename(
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
    export_df = _prepare_export_dataframe(result)
    export_df.to_csv(output_path, index=False, encoding="utf-8-sig")


def export_to_excel(result: AnalysisResult, output_path: Path) -> None:
    """Export aged stock results and a weekly summary sheet to Excel (.xlsx)."""
    export_df = _prepare_export_dataframe(result)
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
    summary_df = pd.DataFrame(summary_rows)

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        summary_df.to_excel(writer, sheet_name="Weekly Summary", index=False)
        export_df.to_excel(writer, sheet_name="Aged Stock Sales", index=False)

        for sheet_name in writer.sheets:
            ws = writer.sheets[sheet_name]
            for column_cells in ws.columns:
                max_len = max((len(str(cell.value or "")) for cell in column_cells), default=10)
                ws.column_dimensions[column_cells[0].column_letter].width = min(max_len + 4, 48)
