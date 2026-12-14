"""Unit tests for Fincon aged stock parsing, weekly grouping, path discovery, and export."""

from __future__ import annotations

from datetime import date
from pathlib import Path

import openpyxl
import pandas as pd
import pytest

from src.analyzer import (
    FinconFileError,
    export_to_csv,
    export_to_excel,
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
        '"SKU-165","USB-C DOCK","009","00261002","CUSTB","13/12/2026","2.00","1200.00","800.00","400.00","33.3","0.0000"',
        # Sold Sun 06/12/2026 (previous Mon-Sun week!), purchased 01/05/2026 -> 219 days (>120)
        '"SKU-219","MONITOR STAND","001","00260999","CUSTC","06/12/2026","1.00","450.00","250.00","200.00","44.4","0.0000"',
        # Exactly 120 days -> should NOT be included (> 120 only)
        '"SKU-120","EXACT 120 DAYS","003","00261003","CUSTD","10/12/2026","1.00","100.00","50.00","50.00","50.0","0.0000"',
        # Credit note / return > 120 days -> excluded unless include_returns=True
        '"SKU-189","15.6"" LAPTOP SLEEVE","003","00011050","CUSTA","11/12/2026","-1.00","-500.00","-300.00","-200.00","40.0","0.0000"',
        # Service item with no purchase date -> excluded
        '"LABOUR","STANDARD LABOUR","003","00261004","CUSTA","11/12/2026","1.00","350.00","0.00","350.00","100.0","0.0000"',
        # Unmatched buy-out item -> excluded
        '"BUY-OUTS","SPECIAL ORDER","003","00261005","CUSTA","11/12/2026","1.00","999.00","800.00","199.00","19.9","0.0000"',
        '"TOTALS:","(INCLUDING TYPE 1 & 2 ITEMS)","","","","","5.00","3099.00","1900.00","1199.00","38.7",""',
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
        '"LABOUR","STANDARD LABOUR",0.00,"1","",""',
    ]
    # Encode with cp1252 containing \x99 trademark byte
    content = "\r\n".join(lines) + "\r\n"
    raw = content.encode("latin1").replace(b"RYZEN\x99", b"RYZEN\x99")
    path.write_bytes(raw)


def test_monday_first_weekly_grouping_and_120_day_threshold(tmp_path: Path) -> None:
    sales_path = tmp_path / "SALESAN.TXT"
    stock_path = tmp_path / "STOCK.TXT"
    _write_sample_sales(sales_path)
    _write_sample_stock(stock_path)

    result = run_analysis(sales_path, stock_path, min_days=120, include_returns=False)

    assert result.stats.aged_sales_count == 3
    assert result.stats.weeks_count == 2
    assert result.stats.returns_excluded_rows == 1
    assert result.stats.unmatched_rows == 1
    assert result.stats.missing_purchase_date_rows == 1
    assert result.stats.total_qty == pytest.approx(4.0)
    assert result.stats.total_sold_price == pytest.approx(2150.0)

    # Newest week first: Mon 07 Dec 2026 - Sun 13 Dec 2026 (contains 07 Dec + 13 Dec!)
    week1, week2 = result.weekly_groups
    assert week1.week_start == date(2026, 12, 7)
    assert week1.week_end == date(2026, 12, 13)
    assert week1.item_count == 2
    assert week1.total_sold_price == pytest.approx(1700.0)
    assert list(week1.rows["invoice_number"]) == ["00261002", "00261001"]

    # Previous week: Mon 30 Nov 2026 - Sun 06 Dec 2026 (contains Sun 06 Dec!)
    assert week2.week_start == date(2026, 11, 30)
    assert week2.week_end == date(2026, 12, 6)
    assert week2.item_count == 1
    assert week2.rows.iloc[0]["invoice_number"] == "00260999"
    assert week2.rows.iloc[0]["sales_rep"] == "001"
    assert week2.rows.iloc[0]["customer_info"] == "CUSTC"
    assert week2.rows.iloc[0]["date_purchased"] == date(2026, 5, 1)


def test_include_returns_toggle(tmp_path: Path) -> None:
    sales_path = tmp_path / "SALESAN.TXT"
    stock_path = tmp_path / "STOCK.TXT"
    _write_sample_sales(sales_path)
    _write_sample_stock(stock_path)

    result = run_analysis(sales_path, stock_path, min_days=120, include_returns=True)
    assert result.stats.aged_sales_count == 4
    assert result.stats.returns_excluded_rows == 0
    assert result.stats.total_sold_price == pytest.approx(1650.0)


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

    # Swapped files should fail cleanly with a clear Fincon error
    with pytest.raises(FinconFileError, match="SALESAN.TXT"):
        load_sales_data(stock_path)

    with pytest.raises(FinconFileError, match="STOCK.TXT"):
        load_stock_data(sales_path)


def test_export_csv_and_excel(tmp_path: Path) -> None:
    sales_path = tmp_path / "SALESAN.TXT"
    stock_path = tmp_path / "STOCK.TXT"
    _write_sample_sales(sales_path)
    _write_sample_stock(stock_path)

    result = run_analysis(sales_path, stock_path)

    csv_out = tmp_path / "out.csv"
    xlsx_out = tmp_path / "out.xlsx"
    export_to_csv(result, csv_out)
    export_to_excel(result, xlsx_out)

    csv_df = pd.read_csv(csv_out)
    assert len(csv_df) == 3
    assert "Invoice Number" in csv_df.columns
    assert "Sold Price" in csv_df.columns

    wb = openpyxl.load_workbook(xlsx_out)
    assert wb.sheetnames == ["Weekly Summary", "Aged Stock Sales"]
    assert wb["Weekly Summary"].max_row == 3  # header + 2 weeks
    assert wb["Aged Stock Sales"].max_row == 4  # header + 3 items
