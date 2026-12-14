"""Strict unit and regression tests for aged stock parsing, credit removal, rep groups, and commissions."""

from __future__ import annotations

from datetime import date
from pathlib import Path

import openpyxl
import pandas as pd
import pytest

from src.analyzer import (
    FinconFileError,
    analyze_aged_stock,
    apply_rep_reallocations,
    calculate_item_commission,
    export_to_csv,
    export_to_excel,
    filter_analysis_result,
    filter_and_sort_result,
    get_column_filter_values,
    load_sales_data,
    load_stock_data,
    resolve_invoice_matches,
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
        # Sold Mon 07/12/2026, purchased 01/06/2026 -> 189 days (>120), Rep 003, unit=500 -> comm R20
        '"SKU-189","15.6"" LAPTOP SLEEVE","003","00261001","CUSTA","07/12/2026","1.00","500.00","300.00","200.00","40.0","0.0000"',
        '"TOTALS:","","","","","","1.00","500.00","300.00","200.00","40.0",""',
        # Sold Sun 13/12/2026 (same Mon-Sun week!), Rep 009, qty 2, retail 1200 -> unit=600 -> comm R20*2=R40
        '"SKU-165","USB-C DOCK","009","00261002","CUSTB","13/12/2026","2.00","1,200.00","800.00","400.00","33.3","0.0000"',
        # Sold Sun 06/12/2026 (prev week!), Rep 001, retail 450 -> comm R20
        '"SKU-219","MONITOR STAND","001","00260999","CUSTC","06/12/2026","1.00","450.00","250.00","200.00","44.4","0.0000"',
        # Exactly 120 days -> MUST NOT be included
        '"SKU-120","EXACT 120 DAYS","003","00261003","CUSTD","10/12/2026","1.00","100.00","50.00","50.00","50.0","0.0000"',
        # Exactly 121 days -> MUST be included, Rep 003, retail 150, profit 60 -> 5%=7.5->clamped 10 -> comm R10
        '"SKU-121","EXACT 121 DAYS","003","00261006","CUSTE","10/12/2026","1.00","150.00","90.00","60.00","40.0","0.0000"',
        # Item sold on 08/12/2026 AND credited on 11/12/2026 -> MUST automatically come off the list!
        '"SKU-CRED","CREDITED ITEM","003","00261010","CUSTA","08/12/2026","1.00","600.00","400.00","200.00","33.3","0.0000"',
        '"SKU-CRED","CREDITED ITEM","003","00011050","CUSTA","11/12/2026","-1.00","-600.00","-400.00","-200.00","33.3","0.0000"',
        # Service item with no purchase date -> excluded
        '"LABOUR","STANDARD LABOUR","003","00261004","CUSTA","11/12/2026","1.00","350.00","0.00","350.00","100.0","0.0000"',
        # Type 1 non-stock item with an LPDATE -> MUST still be excluded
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
        '"SKU-CRED","CREDITED ITEM",400.00,"0","01/01/2025","01/06/2026"',
        '"LABOUR","STANDARD LABOUR",0.00,"1","",""',
        '"TYPE1-WITH-DATE","DATA RECOVERY FEE",0.00,"1","01/01/2020","01/01/2020"',
    ]
    content = "\r\n".join(lines) + "\r\n"
    path.write_bytes(content.encode("latin1"))


def test_commission_brackets_r10_increments_per_unit_and_profit_cap() -> None:
    # 0 - 1000: R10-R20, 5%
    assert calculate_item_commission(100.0, 50.0, 1.0) == 10.0  # 5% = 5 -> clamped min 10
    assert calculate_item_commission(250.0, 100.0, 1.0) == 10.0  # 5% = 12.5 -> nearest R10 = 10
    assert calculate_item_commission(500.0, 100.0, 1.0) == 20.0  # 5% = 25 -> clamped max 20

    # 1000 - 4000: R20-R50, 3.5%
    assert calculate_item_commission(1000.0, 300.0, 1.0) == 40.0  # 3.5% = 35 -> half-up R10 = 40
    assert calculate_item_commission(2000.0, 300.0, 1.0) == 50.0  # 3.5% = 70 -> clamped max 50

    # 4000 - 9000: R50-R150, 2%
    assert calculate_item_commission(4000.0, 500.0, 1.0) == 80.0  # 2% = 80
    assert calculate_item_commission(8000.0, 900.0, 1.0) == 150.0  # 2% = 160 -> clamped max 150

    # 9000 - 13000: R150-R200, 1.5-2% (1.75% midpoint)
    assert calculate_item_commission(9000.0, 1000.0, 1.0) == 160.0  # 1.75% = 157.5 -> 160
    assert calculate_item_commission(12000.0, 2000.0, 1.0) == 200.0  # 1.75% = 210 -> clamped 200

    # 13000+: R250 flat
    assert calculate_item_commission(13000.0, 2000.0, 1.0) == 250.0
    assert calculate_item_commission(50000.0, 5000.0, 1.0) == 250.0

    # Per-unit on multi-qty (e.g. 2 items at R1000 each -> R40 * 2 = R80)
    assert calculate_item_commission(2000.0, 500.0, 2.0) == 80.0

    # Profit cap & R10 increments
    assert calculate_item_commission(500.0, 19.99, 1.0) == 10.0  # <= 19.99 in R10 increments
    assert calculate_item_commission(500.0, 9.99, 1.0) == 0.0  # < R10 profit -> R0
    assert calculate_item_commission(500.0, 0.0, 1.0) == 0.0
    assert calculate_item_commission(500.0, -50.0, 1.0) == 0.0
    assert calculate_item_commission(0.0, 100.0, 1.0) == 0.0


def test_monday_weeks_rep_groups_credit_removal_and_commissions(tmp_path: Path) -> None:
    sales_path = tmp_path / "SALESAN.TXT"
    stock_path = tmp_path / "STOCK.TXT"
    _write_sample_sales(sales_path)
    _write_sample_stock(stock_path)

    result = run_analysis(sales_path, stock_path, min_days=120)

    # Credited item SKU-CRED removed automatically; remaining = 4 aged lines
    assert result.stats.credited_items_removed == 1
    assert result.stats.aged_sales_count == 4
    assert result.stats.weeks_count == 2
    assert result.stats.unmatched_rows == 1
    assert result.stats.non_stock_excluded_rows == 2
    assert result.stats.total_qty == pytest.approx(5.0)
    assert result.stats.total_sold_price == pytest.approx(2645.0)
    # Commissions: SKU-189 (20) + SKU-165 (40) + SKU-121 (10) + SKU-219 (20) = 90
    assert result.stats.total_commission == pytest.approx(90.0)
    assert "SKU-CRED" not in set(result.dataframe["item_number"])

    week1, week2 = result.weekly_groups
    assert (week1.week_start, week1.week_end) == (date(2026, 12, 7), date(2026, 12, 13))
    assert week1.total_commission == pytest.approx(70.0)
    assert [rg.sales_rep for rg in week1.rep_groups] == ["003", "009"]

    rep003, rep009 = week1.rep_groups
    assert rep003.item_count == 2
    assert rep003.total_sold_price == pytest.approx(747.50)
    assert rep003.total_commission == pytest.approx(30.0)
    assert rep009.item_count == 1
    assert rep009.total_sold_price == pytest.approx(1380.0)
    assert rep009.total_commission == pytest.approx(40.0)

    assert (week2.week_start, week2.week_end) == (date(2026, 11, 30), date(2026, 12, 6))
    assert [rg.sales_rep for rg in week2.rep_groups] == ["001"]
    assert week2.rep_groups[0].total_commission == pytest.approx(20.0)


def test_partial_credit_and_chronological_credit_matching(tmp_path: Path) -> None:
    sales_path = tmp_path / "SALESAN.TXT"
    stock_path = tmp_path / "STOCK.TXT"
    sales_path.write_text(
        '"ITEM NUMBER","DESCRIPTION","REP","DOCNO","ACCNO","DATE","QUANTITY","RETAIL","GROSS"\n'
        # Prior sale qty 3 -> 1 credited -> net qty 2
        '"SKU-MULTI","MULTI","001","INV-1","CUST1","05/12/2026","3.00","1500.00","600.00"\n'
        '"SKU-MULTI","MULTI","001","CRD-1","CUST1","08/12/2026","-1.00","-500.00","-200.00"\n'
        # Credit on 08/12 must NOT cancel a later sale on 10/12
        '"SKU-LATER","LATER","002","CRD-2","CUST2","08/12/2026","-1.00","-500.00","-200.00"\n'
        '"SKU-LATER","LATER","002","INV-2","CUST2","10/12/2026","1.00","500.00","200.00"\n',
        encoding="utf-8",
    )
    stock_path.write_text(
        '"STOCKNO","DESCRIP","ITEMTYPE","LPDATE"\n'
        '"SKU-MULTI","MULTI","0","01/01/2026"\n'
        '"SKU-LATER","LATER","0","01/01/2026"\n',
        encoding="utf-8",
    )

    result = run_analysis(sales_path, stock_path, min_days=120)
    assert result.stats.aged_sales_count == 2
    multi = result.dataframe[result.dataframe["item_number"] == "SKU-MULTI"].iloc[0]
    later = result.dataframe[result.dataframe["item_number"] == "SKU-LATER"].iloc[0]
    assert multi["quantity"] == pytest.approx(2.0)
    assert multi["sold_price"] == pytest.approx(1150.0)
    assert multi["profit"] == pytest.approx(460.0)
    assert multi["commission"] == pytest.approx(40.0)  # unit=575 -> 20 * 2 = 40
    assert later["quantity"] == pytest.approx(1.0)
    assert later["commission"] == pytest.approx(20.0)


def test_year_boundary_and_leap_year_monday_weeks(tmp_path: Path) -> None:
    sales_path = tmp_path / "SALESAN.TXT"
    stock_path = tmp_path / "STOCK.TXT"
    sales_lines = [
        '"ITEM NUMBER","DESCRIPTION","REP","DOCNO","ACCNO","DATE","QUANTITY","RETAIL","GROSS"',
        '"SKU-A","ITEM A","001","INV-1","C1","31/12/2025","1.00","100.00","50.00"',
        '"SKU-A","ITEM A","001","INV-2","C1","04/01/2026","1.00","200.00","80.00"',
        '"SKU-B","ITEM B","002","INV-3","C2","29/02/2024","1.00","300.00","90.00"',
        '"SKU-B","ITEM B","002","INV-4","C2","03/03/2024","1.00","400.00","120.00"',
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


def test_blank_sales_description_fallback_and_negative_days(tmp_path: Path) -> None:
    sales_path = tmp_path / "SALESAN.TXT"
    stock_path = tmp_path / "STOCK.TXT"
    sales_path.write_text(
        '"ITEM NUMBER","DESCRIPTION","REP","DOCNO","ACCNO","DATE","QUANTITY","RETAIL","GROSS"\n'
        '"SKU-OLD","","001","INV-1","C1","10/12/2026","1.00","100.00","40.00"\n'
        '"SKU-RESTOCK","RESTOCKED","001","INV-2","C1","10/11/2026","1.00","100.00","40.00"\n',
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
        '"ITEM NUMBER","DESCRIPTION","REP","DOCNO","ACCNO","DATE","Date ","QUANTITY","RETAIL","GROSS"\n'
        '"A","B","001","1","C1","10/12/2026","10/12/2026","1.00","10.00","5.00"\n',
        encoding="utf-8",
    )
    with pytest.raises(FinconFileError, match="duplicate column"):
        load_sales_data(dup_sales)

    bad_dates = tmp_path / "BAD_DATES.TXT"
    bad_dates.write_text(
        '"ITEM NUMBER","DESCRIPTION","REP","DOCNO","ACCNO","DATE","QUANTITY","RETAIL","GROSS"\n'
        '"A","B","001","1","C1","2026-12-10","1.00","10.00","5.00"\n',
        encoding="utf-8",
    )
    with pytest.raises(FinconFileError, match="DD/MM/YYYY"):
        load_sales_data(bad_dates)


def test_filter_recomputes_rep_groups_and_commissions(tmp_path: Path) -> None:
    sales_path = tmp_path / "SALESAN.TXT"
    stock_path = tmp_path / "STOCK.TXT"
    _write_sample_sales(sales_path)
    _write_sample_stock(stock_path)

    result = run_analysis(sales_path, stock_path, min_days=120)
    filtered = filter_analysis_result(result, "CUSTB")
    assert filtered.stats.aged_sales_count == 1
    assert filtered.stats.weeks_count == 1
    assert filtered.stats.total_qty == pytest.approx(2.0)
    assert filtered.stats.total_sold_price == pytest.approx(1380.0)
    assert filtered.stats.total_commission == pytest.approx(40.0)
    assert len(filtered.weekly_groups[0].rep_groups) == 1
    assert filtered.weekly_groups[0].rep_groups[0].sales_rep == "009"

    empty_filtered = filter_analysis_result(result, "DOES_NOT_EXIST")
    assert empty_filtered.stats.aged_sales_count == 0
    assert empty_filtered.weekly_groups == []
    assert empty_filtered.stats.total_commission == 0.0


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


def test_export_csv_and_3_sheet_excel_formatting(tmp_path: Path) -> None:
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
    assert "Commission" in csv_df.columns
    assert "Profit" in csv_df.columns

    wb = openpyxl.load_workbook(xlsx_out)
    assert wb.sheetnames == ["Rep Summary (Weekly)", "Weekly Summary", "Aged Stock Sales"]
    rep_ws = wb["Rep Summary (Weekly)"]
    summary_ws = wb["Weekly Summary"]
    detail_ws = wb["Aged Stock Sales"]

    # header + 3 rep-week rows + GRAND TOTAL
    assert rep_ws.max_row == 5
    assert rep_ws.cell(row=5, column=1).value == "GRAND TOTAL"
    assert rep_ws.cell(row=5, column=7).value == pytest.approx(90.0)
    assert rep_ws.cell(row=2, column=7).number_format == "#,##0.00"

    assert summary_ws.max_row == 4  # header + 2 weeks + GRAND TOTAL
    assert summary_ws.cell(row=4, column=8).value == pytest.approx(90.0)

    assert detail_ws.max_row == 5  # header + 4 items
    assert detail_ws.cell(row=2, column=13).number_format == "#,##0.00"

    empty_result = filter_analysis_result(result, "NO_MATCH")
    empty_xlsx = tmp_path / "empty.xlsx"
    export_to_excel(empty_result, empty_xlsx)
    empty_wb = openpyxl.load_workbook(empty_xlsx)
    assert empty_wb["Rep Summary (Weekly)"].cell(row=1, column=2).value == "Sales Rep"


def test_real_fincon_files_regression_if_present() -> None:
    repo_root = Path(__file__).resolve().parent.parent
    sales_path, stock_path = discover_fincon_files(repo_root)
    if sales_path is None or stock_path is None:
        pytest.skip("Local SALESAN.TXT / STOCK.TXT sample files not present.")

    result = run_analysis(sales_path, stock_path, min_days=120)
    assert result.stats.total_sales_rows == 2064
    assert result.stats.credited_items_removed == 9
    assert result.stats.aged_sales_count == 130
    assert result.stats.weeks_count == 7
    assert result.stats.total_qty == pytest.approx(161.0)
    assert result.stats.total_sold_price == pytest.approx(133736.0)
    assert result.stats.total_profit == pytest.approx(28692.17)
    assert result.stats.total_commission == pytest.approx(3510.0)
    for group in result.weekly_groups:
        assert group.week_start.weekday() == 0
        assert group.week_end.weekday() == 6
        assert sum(rg.total_commission for rg in group.rep_groups) == pytest.approx(
            group.total_commission
        )


def test_invoice_reallocation_smart_match_and_export(tmp_path: Path) -> None:
    sales_path = tmp_path / "SALESAN.TXT"
    stock_path = tmp_path / "STOCK.TXT"
    # Multi-line invoice 00261001 under Rep 003 (SKU-189 + SKU-165, both >120 days)
    extra = [
        '"SKU-165","USB-C DOCK","003","00261001","CUSTA","07/12/2026","1.00","150.00","90.00","60.00","40.0","0.0000"'
    ]
    _write_sample_sales(sales_path, extra_rows=extra)
    _write_sample_stock(stock_path)

    result = run_analysis(sales_path, stock_path, min_days=120)
    assert resolve_invoice_matches(result, "261001") == ["00261001"]
    assert resolve_invoice_matches(result, "00261001") == ["00261001"]
    assert resolve_invoice_matches(result, "999999") == []

    reallocated = apply_rep_reallocations(result, {"00261001": "Liam"})
    week1 = reallocated.weekly_groups[0]
    assert [rg.sales_rep for rg in week1.rep_groups] == ["003", "009", "Liam"]

    liam_group = next(rg for rg in week1.rep_groups if rg.sales_rep == "Liam")
    assert liam_group.item_count == 2  # both lines on invoice 00261001 moved
    assert liam_group.total_sold_price == pytest.approx(747.50)
    assert liam_group.total_commission == pytest.approx(30.0)

    rep003_group = next(rg for rg in week1.rep_groups if rg.sales_rep == "003")
    assert rep003_group.item_count == 1
    assert rep003_group.total_commission == pytest.approx(10.0)

    xlsx_out = tmp_path / "realloc.xlsx"
    export_to_excel(reallocated, xlsx_out)
    wb = openpyxl.load_workbook(xlsx_out)
    rep_ws = wb["Rep Summary (Weekly)"]
    rep_names = [rep_ws.cell(row=r, column=2).value for r in range(2, rep_ws.max_row)]
    assert "Liam" in rep_names


def test_column_filters_and_typed_sorting(tmp_path: Path) -> None:
    sales_path = tmp_path / "SALESAN.TXT"
    stock_path = tmp_path / "STOCK.TXT"
    _write_sample_sales(sales_path)
    _write_sample_stock(stock_path)

    result = run_analysis(sales_path, stock_path, min_days=120)
    rep_vals = get_column_filter_values(result, "sales_rep")
    assert rep_vals == ["001", "003", "009"]

    price_vals = get_column_filter_values(result, "sold_price")
    assert price_vals == ["172.50", "517.50", "575.00", "1,380.00"]

    # Column filter on customer_info + sort by sold_price descending
    filtered = filter_and_sort_result(
        result,
        column_filters={"sales_rep": {"003", "009"}},
        sort_field="sold_price",
        sort_ascending=False,
    )
    assert filtered.stats.aged_sales_count == 3
    week1 = filtered.weekly_groups[0]
    # Rep 009 (1380.00) precedes Rep 003 (747.50) when sorted by sold_price descending
    assert [rg.sales_rep for rg in week1.rep_groups] == ["009", "003"]
    assert list(week1.rep_groups[1].rows["sold_price"]) == [575.0, 172.5]

    # Sort by date_sold ascending reverses week order too
    date_asc = filter_and_sort_result(result, sort_field="date_sold", sort_ascending=True)
    assert date_asc.weekly_groups[0].week_start < date_asc.weekly_groups[1].week_start
