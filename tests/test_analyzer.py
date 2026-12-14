"""Strict unit and regression tests for Fincon aged stock parsing, grouping, and exports."""

from __future__ import annotations

from datetime import date
from pathlib import Path

import openpyxl
import pandas as pd
import pytest

from src.analyzer import (
    FinconFileError,
    analyze_aged_stock,
    export_to_csv,
    export_to_excel,
    filter_analysis_result,
    load_sales_data,
    load_stock_data,
    run_analysis,
)
from src.paths import discover_fincon_files


def _write_sample_sales(path: Path, extra_rows: list[str] | None = None) -> None:
    lines = [
        '"YEAR:","CURRENT"',
        '"REPORT:","COMPLETE REPORT"',
        '"LOCATION:","00: DEFAULT LOCATION"',
        "",
        '"ITEM NUMBER","DESCRIPTION","REP","DOCNO","ACCNO","DATE","QUANTITY","RETAIL","COST","GROSS","%","SIZE FACTOR"',
        # Sold Mon 07/12/2026, purchased 01/06/2026 -> 189 days (>120)
        '"SKU-189","15.6"" LAPTOP SLEEVE","003","00261001","CUSTA","07/12/2026","1.00","500.00","300.00","200.00","40.0","0.0000"',
        '"TOTALS:","","","","","","1.00","500.00","300.00","200.00","40.0",""',
        # Sold Sun 13/12/2026 (same Mon-Sun week as 07/12/2026!), purchased 01/07/2026 -> 165 days (>120)
        '"SKU-165","USB-C DOCK","009","00261002","CUSTB","13/12/2026","2.00","1,200.00","800.00","400.00","33.3","0.0000"',
        # Sold Sun 06/12/2026 (previous Mon-Sun week!), purchased 01/05/2026 -> 219 days (>120)
        '"SKU-219","MONITOR STAND","001","00260999","CUSTC","06/12/2026","1.00","450.00","250.00","200.00","44.4","0.0000"',
        # Exactly 120 days -> MUST NOT be included (strictly > 120)
        '"SKU-120","EXACT 120 DAYS","003","00261003","CUSTD","10/12/2026","1.00","100.00","50.00","50.00","50.0","0.0000"',
        # Exactly 121 days -> MUST be included
        '"SKU-121","EXACT 121 DAYS","003","00261006","CUSTE","10/12/2026","1.00","150.00","90.00","60.00","40.0","0.0000"',
        # Credit note / return > 120 days -> excluded unless include_returns=True
        '"SKU-189","15.6"" LAPTOP SLEEVE","003","00011050","CUSTA","11/12/2026","-1.00","-500.00","-300.00","-200.00","40.0","0.0000"',
        # Service item with no purchase date -> excluded
        '"LABOUR","STANDARD LABOUR","003","00261004","CUSTA","11/12/2026","1.00","350.00","0.00","350.00","100.0","0.0000"',
        # Type 1 non-stock item that happens to have an LPDATE -> MUST still be excluded!
        '"TYPE1-WITH-DATE","DATA RECOVERY FEE","003","00261007","CUSTA","11/12/2026","1.00","600.00","0.00","600.00","100.0","0.0000"',
        # Unmatched buy-out item -> excluded
        '"BUY-OUTS","SPECIAL ORDER","003","00261005","CUSTA","11/12/2026","1.00","999.00","800.00","199.00","19.9","0.0000"',
        '"TOTALS:","(INCLUDING TYPE 1 & 2 ITEMS)","","","","","7.00","3849.00","2090.00","1759.00","45.7",""',
    ]
    if extra_rows:
        lines.extend(extra_rows)
    path.write_bytes(("\r\n".join(lines) + "\r\n").encode("cp1252"))


def _write_sample_stock(path: Path) -> None:
    lines = [
        '"STOCKNO","DESCRIP","COST","ITEMTYPE","FIRSTACQ","LPDATE"',
        '"SKU-189","15.6"" LAPTOP SLEEVE",300.00,"0","01/01/2025","01/06/2026"',
        '"SKU-165","RYZEN\x99 USB-C DOCK",400.00,"0","01/01/2025","01/07/2026"',
        '"SKU-219","MONITOR STAND",250.00,"0","01/01/2025","01/05/2026"',
        '"SKU-120","EXACT 120 DAYS",50.00,"0","12/08/2026","12/08/2026"',
        '"SKU-121","EXACT 121 DAYS",90.00,"0","11/08/2026","11/08/2026"',
        '"LABOUR","STANDARD LABOUR",0.00,"1","",""',
        '"TYPE1-WITH-DATE","DATA RECOVERY FEE",0.00,"1","01/01/2020","01/01/2020"',
    ]
    content = "\r\n".join(lines) + "\r\n"
    path.write_bytes(content.encode("latin1"))


def test_monday_first_weekly_grouping_and_strict_criteria(tmp_path: Path) -> None:
    sales_path = tmp_path / "SALESAN.TXT"
    stock_path = tmp_path / "STOCK.TXT"
    _write_sample_sales(sales_path)
    _write_sample_stock(stock_path)

    result = run_analysis(sales_path, stock_path, min_days=120, include_returns=False)

    assert result.stats.aged_sales_count == 4
    assert result.stats.weeks_count == 2
    assert result.stats.returns_excluded_rows == 1
    assert result.stats.unmatched_rows == 1
    assert result.stats.non_stock_excluded_rows == 2  # LABOUR + TYPE1-WITH-DATE
    assert result.stats.missing_purchase_date_rows == 0
    assert result.stats.total_qty == pytest.approx(5.0)
    assert result.stats.total_sold_price == pytest.approx(2300.0)

    # Newest week first: Mon 07 Dec 2026 - Sun 13 Dec 2026 (07 Dec, 10 Dec, 13 Dec)
    week1, week2 = result.weekly_groups
    assert week1.week_start == date(2026, 12, 7)
    assert week1.week_end == date(2026, 12, 13)
    assert week1.item_count == 3
    assert week1.total_sold_price == pytest.approx(1850.0)
    assert list(week1.rows["invoice_number"]) == ["00261002", "00261006", "00261001"]
    assert "SKU-120" not in set(result.dataframe["item_number"])
    assert "TYPE1-WITH-DATE" not in set(result.dataframe["item_number"])

    # Previous week: Mon 30 Nov 2026 - Sun 06 Dec 2026 (Sun 06 Dec)
    assert week2.week_start == date(2026, 11, 30)
    assert week2.week_end == date(2026, 12, 6)
    assert week2.item_count == 1
    assert week2.rows.iloc[0]["invoice_number"] == "00260999"


def test_year_boundary_and_leap_year_monday_weeks(tmp_path: Path) -> None:
    sales_path = tmp_path / "SALESAN.TXT"
    stock_path = tmp_path / "STOCK.TXT"
    sales_lines = [
        '"ITEM NUMBER","DESCRIPTION","REP","DOCNO","ACCNO","DATE","QUANTITY","RETAIL"',
        # Mon 29 Dec 2025 -> Sun 04 Jan 2026 (crosses year!)
        '"SKU-A","ITEM A","001","INV-1","C1","31/12/2025","1.00","100.00"',
        '"SKU-A","ITEM A","001","INV-2","C1","04/01/2026","1.00","200.00"',
        # Mon 26 Feb 2024 -> Sun 03 Mar 2024 (leap year 29 Feb!)
        '"SKU-B","ITEM B","002","INV-3","C2","29/02/2024","1.00","300.00"',
        '"SKU-B","ITEM B","002","INV-4","C2","03/03/2024","1.00","400.00"',
    ]
    stock_lines = [
        '"STOCKNO","DESCRIP","ITEMTYPE","LPDATE"',
        '"SKU-A","ITEM A","0","01/01/2025"',
        '"SKU-B","ITEM B","0","01/01/2023"',
    ]
    sales_path.write_text("\n".join(sales_lines), encoding="utf-8")
    stock_path.write_text("\n".join(stock_lines), encoding="utf-8")

    result = run_analysis(sales_path, stock_path, min_days=120)
    assert result.stats.weeks_count == 2
    yr_week, leap_week = result.weekly_groups
    assert (yr_week.week_start, yr_week.week_end) == (date(2025, 12, 29), date(2026, 1, 4))
    assert yr_week.item_count == 2
    assert (leap_week.week_start, leap_week.week_end) == (date(2024, 2, 26), date(2024, 3, 3))
    assert leap_week.item_count == 2


def test_blank_sales_description_falls_back_to_stock_descrip_and_restock_negative_days(
    tmp_path: Path,
) -> None:
    sales_path = tmp_path / "SALESAN.TXT"
    stock_path = tmp_path / "STOCK.TXT"
    sales_path.write_text(
        '"ITEM NUMBER","DESCRIPTION","REP","DOCNO","ACCNO","DATE","QUANTITY","RETAIL"\n'
        '"SKU-OLD","","001","INV-1","C1","10/12/2026","1.00","100.00"\n'
        '"SKU-RESTOCK","RESTOCKED","001","INV-2","C1","10/11/2026","1.00","100.00"\n',
        encoding="utf-8",
    )
    stock_path.write_text(
        '"STOCKNO","DESCRIP","ITEMTYPE","LPDATE"\n'
        '"SKU-OLD","STOCK FALLBACK DESC","0","01/01/2026"\n'
        '"SKU-RESTOCK","RESTOCKED","0","01/12/2026"\n',
        encoding="utf-8",
    )

    result = run_analysis(sales_path, stock_path, min_days=120)
    assert result.stats.aged_sales_count == 1
    assert result.dataframe.iloc[0]["description"] == "STOCK FALLBACK DESC"

    with pytest.raises(ValueError, match="min_days"):
        analyze_aged_stock(load_sales_data(sales_path), load_stock_data(stock_path), min_days=0)


def test_utf8_bom_plus_cp1252_and_stock_header_scan(tmp_path: Path) -> None:
    sales_path = tmp_path / "SALESAN.TXT"
    stock_path = tmp_path / "STOCK.TXT"
    _write_sample_sales(sales_path)

    # STOCK.TXT starts with UTF-8 BOM, has metadata line before header, and cp1252 \x99 byte later!
    stock_bytes = (
        b"\xef\xbb\xbf"
        b'"REPORT:","STOCK EXPORT"\r\n'
        b'"STOCKNO","DESCRIP","ITEMTYPE","LPDATE"\r\n'
        b'"SKU-189","15.6"" LAPTOP SLEEVE","0","01/06/2026"\r\n'
        b'"SKU-165","RYZEN\x99 USB-C DOCK","0","01/07/2026"\r\n'
    )
    stock_path.write_bytes(stock_bytes)

    result = run_analysis(sales_path, stock_path, min_days=120)
    assert result.stats.aged_sales_count == 2


def test_duplicate_normalized_headers_and_bad_dates_raise_clean_error(tmp_path: Path) -> None:
    dup_sales = tmp_path / "DUP_SALES.TXT"
    dup_sales.write_text(
        '"ITEM NUMBER","DESCRIPTION","REP","DOCNO","ACCNO","DATE","Date ","QUANTITY","RETAIL"\n'
        '"A","B","001","1","C1","10/12/2026","10/12/2026","1.00","10.00"\n',
        encoding="utf-8",
    )
    with pytest.raises(FinconFileError, match="duplicate column"):
        load_sales_data(dup_sales)

    bad_dates = tmp_path / "BAD_DATES.TXT"
    bad_dates.write_text(
        '"ITEM NUMBER","DESCRIPTION","REP","DOCNO","ACCNO","DATE","QUANTITY","RETAIL"\n'
        '"A","B","001","1","C1","2026-12-10","1.00","10.00"\n',
        encoding="utf-8",
    )
    with pytest.raises(FinconFileError, match="DD/MM/YYYY"):
        load_sales_data(bad_dates)


def test_include_returns_toggle_and_filter_recomputes_totals(tmp_path: Path) -> None:
    sales_path = tmp_path / "SALESAN.TXT"
    stock_path = tmp_path / "STOCK.TXT"
    _write_sample_sales(sales_path)
    _write_sample_stock(stock_path)

    result = run_analysis(sales_path, stock_path, min_days=120, include_returns=True)
    assert result.stats.aged_sales_count == 5
    assert result.stats.returns_excluded_rows == 0
    assert result.stats.total_sold_price == pytest.approx(1800.0)

    filtered = filter_analysis_result(result, "CUSTB")
    assert filtered.stats.aged_sales_count == 1
    assert filtered.stats.weeks_count == 1
    assert filtered.stats.total_qty == pytest.approx(2.0)
    assert filtered.stats.total_sold_price == pytest.approx(1200.0)

    empty_filtered = filter_analysis_result(result, "DOES_NOT_EXIST")
    assert empty_filtered.stats.aged_sales_count == 0
    assert empty_filtered.weekly_groups == []
    assert empty_filtered.stats.total_sold_price == 0.0


def test_case_insensitive_file_discovery(tmp_path: Path) -> None:
    sales = tmp_path / "salesan.txt"
    stock = tmp_path / "Stock.Txt"
    sales.write_text("x", encoding="utf-8")
    stock.write_text("y", encoding="utf-8")

    found_sales, found_stock = discover_fincon_files(tmp_path)
    assert found_sales == sales
    assert found_stock == stock


def test_friendly_errors_on_invalid_or_swapped_files(tmp_path: Path) -> None:
    sales_path = tmp_path / "SALESAN.TXT"
    stock_path = tmp_path / "STOCK.TXT"
    empty_path = tmp_path / "EMPTY.TXT"
    _write_sample_sales(sales_path)
    _write_sample_stock(stock_path)
    empty_path.write_text("", encoding="utf-8")

    with pytest.raises(FinconFileError, match="not found"):
        load_sales_data(tmp_path / "MISSING.TXT")

    with pytest.raises(FinconFileError, match="empty"):
        load_stock_data(empty_path)

    with pytest.raises(FinconFileError, match="SALESAN.TXT"):
        load_sales_data(stock_path)

    with pytest.raises(FinconFileError, match="STOCK.TXT"):
        load_stock_data(sales_path)


def test_export_csv_and_excel_formatting_including_empty(tmp_path: Path) -> None:
    sales_path = tmp_path / "SALESAN.TXT"
    stock_path = tmp_path / "STOCK.TXT"
    _write_sample_sales(sales_path)
    _write_sample_stock(stock_path)

    result = run_analysis(sales_path, stock_path)

    csv_out = tmp_path / "out.csv"
    xlsx_out = tmp_path / "out.xlsx"
    export_to_csv(result, csv_out)
    export_to_excel(result, xlsx_out)

    csv_df = pd.read_csv(csv_out, dtype=str)
    assert len(csv_df) == 4
    assert "Invoice Number" in csv_df.columns
    assert "Sold Price" in csv_df.columns
    assert csv_df["Date Purchased"].iloc[0] in {"01/07/2026", "11/08/2026", "01/06/2026", "01/05/2026"}

    wb = openpyxl.load_workbook(xlsx_out)
    assert wb.sheetnames == ["Weekly Summary", "Aged Stock Sales"]
    summary_ws = wb["Weekly Summary"]
    detail_ws = wb["Aged Stock Sales"]
    assert summary_ws.max_row == 4  # header + 2 weeks + GRAND TOTAL
    assert summary_ws.cell(row=4, column=1).value == "GRAND TOTAL"
    assert summary_ws.cell(row=4, column=6).value == pytest.approx(2300.0)
    assert summary_ws.cell(row=2, column=6).number_format == "#,##0.00"
    assert detail_ws.max_row == 5  # header + 4 items
    assert detail_ws.cell(row=2, column=7).number_format == "DD/MM/YYYY"
    assert detail_ws.cell(row=2, column=11).number_format == "#,##0.00"

    # Exporting empty filtered result preserves headers on both sheets
    empty_result = filter_analysis_result(result, "NO_MATCH")
    empty_xlsx = tmp_path / "empty.xlsx"
    export_to_excel(empty_result, empty_xlsx)
    empty_wb = openpyxl.load_workbook(empty_xlsx)
    assert empty_wb["Weekly Summary"].cell(row=1, column=1).value == "Week (Mon-Sun)"
    assert empty_wb["Aged Stock Sales"].cell(row=1, column=1).value == "Week (Mon-Sun)"


def test_real_fincon_files_regression_if_present() -> None:
    repo_root = Path(__file__).resolve().parent.parent
    sales_path, stock_path = discover_fincon_files(repo_root)
    if sales_path is None or stock_path is None:
        pytest.skip("Local SALESAN.TXT / STOCK.TXT sample files not present.")

    result = run_analysis(sales_path, stock_path, min_days=120, include_returns=False)
    assert result.stats.total_sales_rows == 2064
    assert result.stats.aged_sales_count == 139
    assert result.stats.weeks_count == 7
    assert result.stats.total_qty == pytest.approx(170.0)
    assert result.stats.total_sold_price == pytest.approx(122053.03)
    for group in result.weekly_groups:
        assert group.week_start.weekday() == 0
        assert group.week_end.weekday() == 6
