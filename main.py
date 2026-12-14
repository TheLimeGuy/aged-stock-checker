"""Entry point for Fincon Aged Stock Checker."""

from __future__ import annotations

import sys
import tempfile
from pathlib import Path


def _run_self_test() -> int:
    """Verify frozen/packaged dependencies (pandas, openpyxl, PySide6) work end-to-end."""
    import openpyxl
    import pandas as pd
    from PySide6.QtWidgets import QApplication

    from src.analyzer import (
        apply_rep_reallocations,
        export_to_csv,
        export_to_excel,
        filter_and_sort_result,
        run_analysis,
    )

    with tempfile.TemporaryDirectory() as tmp:
        tmp_dir = Path(tmp)
        sales_path = tmp_dir / "SALESAN.TXT"
        stock_path = tmp_dir / "STOCK.TXT"
        sales_path.write_text(
            '"YEAR:","CURRENT"\n\n'
            '"ITEM NUMBER","DESCRIPTION","REP","DOCNO","ACCNO","DATE","QUANTITY","RETAIL","GROSS"\n'
            '"SKU1","TEST ITEM","001","000001","CUST1","14/12/2026","1.00","500.00","150.00"\n',
            encoding="utf-8",
        )
        stock_path.write_text(
            '"STOCKNO","DESCRIP","ITEMTYPE","LPDATE"\n'
            '"SKU1","TEST ITEM","0","01/06/2026"\n',
            encoding="utf-8",
        )
        result = run_analysis(sales_path, stock_path, min_days=120)
        assert result.stats.aged_sales_count == 1
        assert result.stats.total_sold_price == 575.0
        assert result.stats.total_commission == 20.0
        assert pd.notna(result.dataframe["sold_price"].iloc[0])

        reallocated = apply_rep_reallocations(result, {"000001": "Liam"})
        assert reallocated.weekly_groups[0].rep_groups[0].sales_rep == "Liam"
        filtered = filter_and_sort_result(reallocated, query="Liam", sort_field="sold_price")
        assert filtered.stats.aged_sales_count == 1

        xlsx_path = tmp_dir / "out.xlsx"
        csv_path = tmp_dir / "out.csv"
        export_to_excel(filtered, xlsx_path)
        export_to_csv(filtered, csv_path)
        wb = openpyxl.load_workbook(xlsx_path)
        assert wb.sheetnames == ["Rep Summary (Weekly)", "Weekly Summary", "Aged Stock Sales"]
        assert csv_path.is_file()

    assert QApplication is not None
    return 0


if __name__ == "__main__":
    if "--self-test" in sys.argv:
        raise SystemExit(_run_self_test())

    from src.gui import run_app

    raise SystemExit(run_app())
