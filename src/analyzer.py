"""Fincon Accounting parser, 120-day aged stock analyzer, commission engine, and exporters."""

from __future__ import annotations

import csv
from dataclasses import dataclass
from datetime import date, timedelta
from decimal import Decimal, ROUND_FLOOR, ROUND_HALF_UP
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
    "GROSS",
}

STOCK_REQUIRED_COLUMNS = {"STOCKNO", "LPDATE"}
STOCK_OPTIONAL_COLUMNS = {"DESCRIP", "ITEMTYPE"}
STOCK_COLUMNS_TO_LOAD = STOCK_REQUIRED_COLUMNS | STOCK_OPTIONAL_COLUMNS
NON_STOCK_ITEM_TYPES = {"1", "2"}

# (min_inclusive, max_exclusive, rate, min_comm, max_comm)
COMMISSION_BRACKETS: tuple[tuple[Decimal, Decimal, Decimal, Decimal, Decimal], ...] = (
    (Decimal("0"), Decimal("1000"), Decimal("0.05"), Decimal("10"), Decimal("20")),
    (Decimal("1000"), Decimal("4000"), Decimal("0.035"), Decimal("20"), Decimal("50")),
    (Decimal("4000"), Decimal("9000"), Decimal("0.02"), Decimal("50"), Decimal("150")),
    (Decimal("9000"), Decimal("13000"), Decimal("0.0175"), Decimal("150"), Decimal("200")),
)
FLAT_TOP_THRESHOLD = Decimal("13000")
FLAT_TOP_COMMISSION = Decimal("250")
COMMISSION_INCREMENT = Decimal("10")
VAT_MULTIPLIER = 1.15

NAMED_REPS: tuple[str, ...] = ("Liam", "Amanda", "Lesego", "Tebogo")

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
    "profit",
    "commission",
]


class FinconFileError(Exception):
    """Raised when an input file is missing, unreadable, or has an unexpected format."""


@dataclass(frozen=True)
class AnalysisStats:
    """Summary counts from parsing, credit netting, and commission calculation."""

    total_sales_rows: int
    matched_stock_rows: int
    unmatched_rows: int
    non_stock_excluded_rows: int
    missing_purchase_date_rows: int
    credited_items_removed: int
    aged_sales_count: int
    weeks_count: int
    total_qty: float
    total_sold_price: float
    total_profit: float
    total_commission: float


@dataclass(frozen=True)
class RepGroup:
    """Sales rep subtotal and line items within a single Monday-to-Sunday week."""

    sales_rep: str
    item_count: int
    total_qty: float
    total_sold_price: float
    total_profit: float
    total_commission: float
    rows: pd.DataFrame


@dataclass(frozen=True)
class WeeklyGroup:
    """One Monday-to-Sunday week containing sales rep subgroups of aged stock sales."""

    week_start: date
    week_end: date
    week_label: str
    item_count: int
    total_qty: float
    total_sold_price: float
    total_profit: float
    total_commission: float
    rep_groups: list[RepGroup]
    rows: pd.DataFrame


@dataclass(frozen=True)
class AnalysisResult:
    """Complete result returned by the aged stock analysis pipeline."""

    dataframe: pd.DataFrame
    weekly_groups: list[WeeklyGroup]
    stats: AnalysisStats


def calculate_item_commission(sold_price: float, profit: float, quantity: float) -> float:
    """Calculate item commission in R10 increments, per unit, capped by item profit."""
    qty_dec = Decimal(str(quantity))
    price_dec = Decimal(str(sold_price))
    profit_dec = Decimal(str(profit))

    if qty_dec <= 0 or price_dec <= 0 or profit_dec <= 0:
        return 0.0

    unit_price = price_dec / qty_dec
    if unit_price >= FLAT_TOP_THRESHOLD:
        unit_comm = FLAT_TOP_COMMISSION
    else:
        unit_comm = Decimal("0")
        for lo, hi, rate, min_comm, max_comm in COMMISSION_BRACKETS:
            if lo <= unit_price < hi:
                raw = unit_price * rate
                clamped = min(max(raw, min_comm), max_comm)
                unit_comm = (
                    clamped / COMMISSION_INCREMENT
                ).quantize(Decimal("1"), rounding=ROUND_HALF_UP) * COMMISSION_INCREMENT
                break

    line_comm = unit_comm * qty_dec
    capped = min(line_comm, profit_dec)
    payout = (capped / COMMISSION_INCREMENT).to_integral_value(
        rounding=ROUND_FLOOR
    ) * COMMISSION_INCREMENT
    return float(max(payout, Decimal("0")))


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

    for col in (
        "ITEM NUMBER",
        "DESCRIPTION",
        "REP",
        "DOCNO",
        "ACCNO",
        "DATE",
        "QUANTITY",
        "RETAIL",
        "GROSS",
    ):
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
    df["sold_price"] = (_parse_numeric_series(df["RETAIL"]) * VAT_MULTIPLIER).round(2)
    df["profit"] = (_parse_numeric_series(df["GROSS"]) * VAT_MULTIPLIER).round(2)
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


def _cancel_credited_items(df: pd.DataFrame) -> tuple[pd.DataFrame, int]:
    """Cancel prior positive sales matching Item Number + Customer (sale_date <= credit_date)."""
    pos_df = df[df["quantity"] > 0].copy().reset_index(drop=True)
    cred_df = df[df["quantity"] < 0].copy()

    if pos_df.empty or cred_df.empty:
        return pos_df, 0

    pos_df["_orig_qty"] = pos_df["quantity"].astype(float)
    pos_df["_rem_qty"] = pos_df["quantity"].astype(float)

    # Index positive rows by (ITEM NUMBER, ACCNO) for fast matching
    by_key: dict[tuple[str, str], list[int]] = {}
    for idx, row in pos_df.iterrows():
        key = (row["ITEM NUMBER"], row["ACCNO"])
        by_key.setdefault(key, []).append(idx)

    cred_df = cred_df.sort_values(by=["sale_date", "DOCNO"], ascending=[True, True])
    removed_count = 0

    item_idx = cred_df.columns.get_loc("ITEM NUMBER")
    acc_idx = cred_df.columns.get_loc("ACCNO")
    date_idx = cred_df.columns.get_loc("sale_date")
    qty_idx = cred_df.columns.get_loc("quantity")
    price_idx = cred_df.columns.get_loc("sold_price")

    for cred_row in cred_df.itertuples(index=False, name=None):
        key = (cred_row[item_idx], cred_row[acc_idx])
        candidates = by_key.get(key)
        if not candidates:
            continue

        cred_date = cred_row[date_idx]
        need_qty = abs(float(cred_row[qty_idx]))
        cred_unit_price = abs(float(cred_row[price_idx])) / need_qty if need_qty > 0 else 0.0

        eligible_indices = [
            idx
            for idx in candidates
            if pos_df.at[idx, "_rem_qty"] > 1e-9 and pos_df.at[idx, "sale_date"] <= cred_date
        ]
        if not eligible_indices:
            continue

        # Prefer exact unit-price match first, then newest prior sale first
        eligible_indices.sort(
            key=lambda idx: (
                abs((pos_df.at[idx, "sold_price"] / pos_df.at[idx, "_orig_qty"]) - cred_unit_price)
                < 0.02,
                pos_df.at[idx, "sale_date"],
                pos_df.at[idx, "DOCNO"],
            ),
            reverse=True,
        )

        for idx in eligible_indices:
            if need_qty <= 1e-9:
                break
            rem = pos_df.at[idx, "_rem_qty"]
            take = min(rem, need_qty)
            new_rem = rem - take
            pos_df.at[idx, "_rem_qty"] = new_rem
            need_qty -= take
            if new_rem <= 1e-9:
                removed_count += 1

    kept = pos_df[pos_df["_rem_qty"] > 1e-9].copy()
    partial_mask = kept["_rem_qty"] < (kept["_orig_qty"] - 1e-9)
    if partial_mask.any():
        ratio = kept.loc[partial_mask, "_rem_qty"] / kept.loc[partial_mask, "_orig_qty"]
        kept.loc[partial_mask, "sold_price"] = (kept.loc[partial_mask, "sold_price"] * ratio).round(2)
        kept.loc[partial_mask, "profit"] = (kept.loc[partial_mask, "profit"] * ratio).round(2)
        kept.loc[partial_mask, "quantity"] = kept.loc[partial_mask, "_rem_qty"]

    kept = kept.drop(columns=["_orig_qty", "_rem_qty"]).reset_index(drop=True)
    return kept, removed_count


def _format_week_label(week_start: date, week_end: date) -> str:
    """Format Monday-to-Sunday range label for display and exports."""
    return f"Mon {week_start:%d %b %Y} - Sun {week_end:%d %b %Y}"


def format_field_value(field: str, value: object) -> str:
    """Format a dataframe field consistently for display and Excel-style column filtering."""
    if value is None:
        return ""
    if field in ("date_purchased", "date_sold"):
        return value.strftime("%d/%m/%Y")
    if field == "days_in_store":
        return str(int(value))
    if field == "quantity":
        num = float(value)
        return f"{num:,.2f}" if num % 1 else f"{int(num):,}"
    if field in ("sold_price", "profit"):
        return f"{float(value):,.2f}"
    if field == "commission":
        return f"R {float(value):,.2f}"
    return str(value)


def get_column_filter_values(result: AnalysisResult, field: str) -> list[str]:
    """Return naturally sorted unique display values for `field` across `result`."""
    if result.dataframe.empty or field not in result.dataframe.columns:
        return []

    raw_series = result.dataframe[field]
    if field in ("date_purchased", "date_sold"):
        unique_vals = sorted(set(raw_series.tolist()))
    elif field in ("days_in_store", "quantity", "sold_price", "profit", "commission"):
        unique_vals = sorted(set(raw_series.tolist()), key=float)
    else:
        unique_vals = sorted(set(raw_series.astype(str).tolist()), key=str.casefold)
    return [format_field_value(field, val) for val in unique_vals]


def resolve_invoice_matches(result: AnalysisResult, invoice_query: str) -> list[str]:
    """Match an invoice query against loaded aged invoices (exact, then leading-zero agnostic)."""
    query = invoice_query.strip()
    if not query or result.dataframe.empty:
        return []

    invoices = sorted(set(result.dataframe["invoice_number"].astype(str).tolist()))
    query_upper = query.upper()
    exact = [inv for inv in invoices if inv.upper() == query_upper]
    if exact:
        return exact

    stripped_query = query_upper.lstrip("0")
    if not stripped_query:
        return []
    return [inv for inv in invoices if inv.upper().lstrip("0") == stripped_query]


def _recompute_result_from_df(
    base_stats: AnalysisStats,
    df: pd.DataFrame,
    *,
    sort_field: str | None = None,
    sort_ascending: bool = True,
) -> AnalysisResult:
    """Rebuild WeeklyGroups and AnalysisStats from an updated aged-sales DataFrame."""
    weekly_groups = _build_weekly_groups(
        df, sort_field=sort_field, sort_ascending=sort_ascending
    )
    if weekly_groups:
        ordered_df = pd.concat([rg.rows for wg in weekly_groups for rg in wg.rep_groups], ignore_index=True)
    else:
        ordered_df = df.reset_index(drop=True)

    stats = AnalysisStats(
        total_sales_rows=base_stats.total_sales_rows,
        matched_stock_rows=base_stats.matched_stock_rows,
        unmatched_rows=base_stats.unmatched_rows,
        non_stock_excluded_rows=base_stats.non_stock_excluded_rows,
        missing_purchase_date_rows=base_stats.missing_purchase_date_rows,
        credited_items_removed=base_stats.credited_items_removed,
        aged_sales_count=len(ordered_df),
        weeks_count=len(weekly_groups),
        total_qty=float(ordered_df["quantity"].sum()) if not ordered_df.empty else 0.0,
        total_sold_price=(
            round(float(ordered_df["sold_price"].sum()), 2) if not ordered_df.empty else 0.0
        ),
        total_profit=(
            round(float(ordered_df["profit"].sum()), 2) if not ordered_df.empty else 0.0
        ),
        total_commission=(
            round(float(ordered_df["commission"].sum()), 2) if not ordered_df.empty else 0.0
        ),
    )
    return AnalysisResult(dataframe=ordered_df, weekly_groups=weekly_groups, stats=stats)


def apply_rep_reallocations(
    result: AnalysisResult,
    reallocations: dict[str, str],
) -> AnalysisResult:
    """Return a copy of `result` with invoice sales reps updated per `reallocations`."""
    if not reallocations or result.dataframe.empty:
        return result

    df = result.dataframe.copy()
    for invoice_no, new_rep in reallocations.items():
        mask = df["invoice_number"] == invoice_no
        if mask.any():
            df.loc[mask, "sales_rep"] = new_rep

    df = df.sort_values(
        by=["week_start", "sales_rep", "date_sold", "invoice_number", "item_number"],
        ascending=[False, True, False, True, True],
    ).reset_index(drop=True)
    return _recompute_result_from_df(result.stats, df)


def _sort_dataframe(df: pd.DataFrame, sort_field: str | None, sort_ascending: bool) -> pd.DataFrame:
    """Sort leaf rows cleanly using typed or case-insensitive comparison."""
    if df.empty:
        return df.reset_index(drop=True)
    if not sort_field or sort_field not in df.columns:
        return df.sort_values(
            by=["date_sold", "invoice_number", "item_number"],
            ascending=[False, True, True],
        ).reset_index(drop=True)

    sort_df = df.copy()
    if pd.api.types.is_string_dtype(sort_df[sort_field]) or sort_df[sort_field].dtype == object:
        # Preserve chronological/numeric sorting when column holds date/number objects
        sample = sort_df[sort_field].iloc[0]
        if isinstance(sample, (date, int, float)):
            key_col = sort_df[sort_field]
        else:
            key_col = sort_df[sort_field].astype(str).str.casefold()
    else:
        key_col = sort_df[sort_field]

    sort_df["_sort_key"] = key_col
    sort_df = sort_df.sort_values(
        by=["_sort_key", "date_sold", "invoice_number", "item_number"],
        ascending=[sort_ascending, False, True, True],
        kind="mergesort",
    ).drop(columns=["_sort_key"])
    return sort_df.reset_index(drop=True)


def _build_weekly_groups(
    result_df: pd.DataFrame,
    *,
    sort_field: str | None = None,
    sort_ascending: bool = True,
) -> list[WeeklyGroup]:
    """Group sorted aged sales DataFrame into WeekGroup -> RepGroup hierarchy."""
    if result_df.empty:
        return []

    rep_subtotal_attr = {
        "quantity": "total_qty",
        "sold_price": "total_sold_price",
        "profit": "total_profit",
        "commission": "total_commission",
    }.get(sort_field or "")

    weekly_groups: list[WeeklyGroup] = []
    for week_start, week_df in result_df.groupby("week_start", sort=False):
        week_end = week_df["week_end"].iloc[0]

        rep_groups: list[RepGroup] = []
        for rep, rep_df in week_df.groupby("sales_rep", sort=True):
            rep_sorted = _sort_dataframe(rep_df, sort_field, sort_ascending)
            rep_groups.append(
                RepGroup(
                    sales_rep=str(rep),
                    item_count=len(rep_sorted),
                    total_qty=float(rep_sorted["quantity"].sum()),
                    total_sold_price=round(float(rep_sorted["sold_price"].sum()), 2),
                    total_profit=round(float(rep_sorted["profit"].sum()), 2),
                    total_commission=round(float(rep_sorted["commission"].sum()), 2),
                    rows=rep_sorted,
                )
            )

        if sort_field == "sales_rep":
            rep_groups.sort(key=lambda rg: rg.sales_rep.casefold(), reverse=not sort_ascending)
        elif rep_subtotal_attr is not None:
            rep_groups.sort(
                key=lambda rg: getattr(rg, rep_subtotal_attr),
                reverse=not sort_ascending,
            )

        weekly_groups.append(
            WeeklyGroup(
                week_start=week_start,
                week_end=week_end,
                week_label=week_df["week_label"].iloc[0],
                item_count=len(week_df),
                total_qty=float(week_df["quantity"].sum()),
                total_sold_price=round(float(week_df["sold_price"].sum()), 2),
                total_profit=round(float(week_df["profit"].sum()), 2),
                total_commission=round(float(week_df["commission"].sum()), 2),
                rep_groups=rep_groups,
                rows=week_df.reset_index(drop=True),
            )
        )

    if sort_field == "date_sold":
        weekly_groups.sort(key=lambda wg: wg.week_start, reverse=not sort_ascending)
    else:
        weekly_groups.sort(key=lambda wg: wg.week_start, reverse=True)
    return weekly_groups


def analyze_aged_stock(
    sales_df: pd.DataFrame,
    stock_df: pd.DataFrame,
    *,
    min_days: int = 120,
) -> AnalysisResult:
    """Join sales with stock purchase dates, cancel credits, compute commissions, and group."""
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
    filtered, credited_items_removed = _cancel_credited_items(over_threshold)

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
                credited_items_removed=credited_items_removed,
                aged_sales_count=0,
                weeks_count=0,
                total_qty=0.0,
                total_sold_price=0.0,
                total_profit=0.0,
                total_commission=0.0,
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

    sold_prices = filtered["sold_price"].astype(float).round(2)
    profits = filtered["profit"].astype(float).round(2)
    quantities = filtered["quantity"].astype(float)
    commissions = [
        calculate_item_commission(sp, pr, q)
        for sp, pr, q in zip(sold_prices, profits, quantities, strict=True)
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
            "quantity": quantities.values,
            "sold_price": sold_prices.values,
            "profit": profits.values,
            "commission": commissions,
        }
    )

    result_df = result_df.sort_values(
        by=["week_start", "sales_rep", "date_sold", "invoice_number", "item_number"],
        ascending=[False, True, False, True, True],
    ).reset_index(drop=True)

    weekly_groups = _build_weekly_groups(result_df)
    stats = AnalysisStats(
        total_sales_rows=total_sales_rows,
        matched_stock_rows=matched_stock_rows,
        unmatched_rows=unmatched_rows,
        non_stock_excluded_rows=non_stock_excluded_rows,
        missing_purchase_date_rows=missing_purchase_date_rows,
        credited_items_removed=credited_items_removed,
        aged_sales_count=len(result_df),
        weeks_count=len(weekly_groups),
        total_qty=float(result_df["quantity"].sum()),
        total_sold_price=round(float(result_df["sold_price"].sum()), 2),
        total_profit=round(float(result_df["profit"].sum()), 2),
        total_commission=round(float(result_df["commission"].sum()), 2),
    )
    return AnalysisResult(dataframe=result_df, weekly_groups=weekly_groups, stats=stats)


def filter_and_sort_result(
    result: AnalysisResult,
    *,
    query: str = "",
    column_filters: dict[str, set[str]] | None = None,
    sort_field: str | None = None,
    sort_ascending: bool = True,
) -> AnalysisResult:
    """Apply text search, Excel-style per-column filters, and sorting to `result`."""
    if result.dataframe.empty:
        return result

    df = result.dataframe
    mask = pd.Series(True, index=df.index)

    needle = query.strip().lower()
    if needle:
        mask &= (
            df["invoice_number"].str.lower().str.contains(needle, regex=False)
            | df["item_number"].str.lower().str.contains(needle, regex=False)
            | df["description"].str.lower().str.contains(needle, regex=False)
            | df["sales_rep"].str.lower().str.contains(needle, regex=False)
            | df["customer_info"].str.lower().str.contains(needle, regex=False)
        )

    if column_filters:
        for field, allowed_values in column_filters.items():
            if field not in df.columns:
                continue
            formatted = df[field].map(lambda val, f=field: format_field_value(f, val))
            mask &= formatted.isin(allowed_values)

    filtered_df = df[mask].reset_index(drop=True)
    return _recompute_result_from_df(
        result.stats,
        filtered_df,
        sort_field=sort_field,
        sort_ascending=sort_ascending,
    )


def filter_analysis_result(result: AnalysisResult, query: str) -> AnalysisResult:
    """Filter an AnalysisResult by search text and recompute week/rep groups and totals."""
    return filter_and_sort_result(result, query=query)


def run_analysis(
    sales_path: Path,
    stock_path: Path,
    *,
    min_days: int = 120,
) -> AnalysisResult:
    """Load both Fincon files and run the aged stock analysis."""
    sales_df = load_sales_data(sales_path)
    stock_df = load_stock_data(stock_path)
    return analyze_aged_stock(sales_df, stock_df, min_days=min_days)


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
            "profit": "Profit",
            "commission": "Commission",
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
    """Export rep weekly summary, weekly summary, and item details to Excel (.xlsx)."""
    export_df = _prepare_export_dataframe(result, format_dates=False)

    rep_columns = [
        "Week (Mon-Sun)",
        "Sales Rep",
        "Items Sold",
        "Total Quantity",
        "Total Sold Price",
        "Total Profit",
        "Commission Earned",
    ]
    rep_rows = [
        {
            "Week (Mon-Sun)": g.week_label,
            "Sales Rep": rg.sales_rep,
            "Items Sold": rg.item_count,
            "Total Quantity": rg.total_qty,
            "Total Sold Price": round(rg.total_sold_price, 2),
            "Total Profit": round(rg.total_profit, 2),
            "Commission Earned": round(rg.total_commission, 2),
        }
        for g in result.weekly_groups
        for rg in g.rep_groups
    ]
    rep_df = pd.DataFrame(rep_rows, columns=rep_columns)

    summary_columns = [
        "Week (Mon-Sun)",
        "Week Start (Monday)",
        "Week End (Sunday)",
        "Items Sold",
        "Total Quantity",
        "Total Sold Price",
        "Total Profit",
        "Total Commission",
    ]
    summary_rows = [
        {
            "Week (Mon-Sun)": g.week_label,
            "Week Start (Monday)": g.week_start,
            "Week End (Sunday)": g.week_end,
            "Items Sold": g.item_count,
            "Total Quantity": g.total_qty,
            "Total Sold Price": round(g.total_sold_price, 2),
            "Total Profit": round(g.total_profit, 2),
            "Total Commission": round(g.total_commission, 2),
        }
        for g in result.weekly_groups
    ]
    summary_df = pd.DataFrame(summary_rows, columns=summary_columns)

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        rep_df.to_excel(writer, sheet_name="Rep Summary (Weekly)", index=False)
        summary_df.to_excel(writer, sheet_name="Weekly Summary", index=False)
        export_df.to_excel(writer, sheet_name="Aged Stock Sales", index=False)

        bold_font = Font(bold=True)
        rep_ws = writer.sheets["Rep Summary (Weekly)"]
        if rep_rows:
            r_tot = rep_ws.max_row + 1
            rep_ws.cell(row=r_tot, column=1, value="GRAND TOTAL").font = bold_font
            for col_idx, val in (
                (3, result.stats.aged_sales_count),
                (4, result.stats.total_qty),
                (5, round(result.stats.total_sold_price, 2)),
                (6, round(result.stats.total_profit, 2)),
                (7, round(result.stats.total_commission, 2)),
            ):
                rep_ws.cell(row=r_tot, column=col_idx, value=val).font = bold_font

        summary_ws = writer.sheets["Weekly Summary"]
        if summary_rows:
            s_tot = summary_ws.max_row + 1
            summary_ws.cell(row=s_tot, column=1, value="GRAND TOTAL").font = bold_font
            for col_idx, val in (
                (4, result.stats.aged_sales_count),
                (5, result.stats.total_qty),
                (6, round(result.stats.total_sold_price, 2)),
                (7, round(result.stats.total_profit, 2)),
                (8, round(result.stats.total_commission, 2)),
            ):
                summary_ws.cell(row=s_tot, column=col_idx, value=val).font = bold_font

        _format_excel_sheet(
            rep_ws,
            date_headers=set(),
            currency_headers={"Total Sold Price", "Total Profit", "Commission Earned"},
            qty_headers={"Total Quantity"},
            int_headers={"Items Sold"},
        )
        _format_excel_sheet(
            summary_ws,
            date_headers={"Week Start (Monday)", "Week End (Sunday)"},
            currency_headers={"Total Sold Price", "Total Profit", "Total Commission"},
            qty_headers={"Total Quantity"},
            int_headers={"Items Sold"},
        )
        _format_excel_sheet(
            writer.sheets["Aged Stock Sales"],
            date_headers={"Date Purchased", "Date Sold"},
            currency_headers={"Sold Price", "Profit", "Commission"},
            qty_headers={"Quantity"},
            int_headers={"Days in Store"},
        )
