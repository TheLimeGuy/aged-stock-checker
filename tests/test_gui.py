"""Headless PySide6 GUI tests for AgedStockWindow."""

from __future__ import annotations

import os
import time
from pathlib import Path

import pandas as pd
import pytest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtCore import QCoreApplication, QEventLoop
from PySide6.QtWidgets import QApplication, QFileDialog, QMessageBox

from src.gui import AgedStockWindow
from tests.test_analyzer import _write_sample_sales, _write_sample_stock


@pytest.fixture(scope="module")
def qapp() -> QApplication:
    app = QApplication.instance()
    if app is None:
        app = QApplication([])
    return app


def _wait_until_loaded(window: AgedStockWindow, timeout_seconds: float = 10.0) -> None:
    deadline = time.monotonic() + timeout_seconds
    while time.monotonic() < deadline:
        QCoreApplication.processEvents(QEventLoop.ProcessEventsFlag.AllEvents)
        if window._worker_thread is None:
            return
        time.sleep(0.02)
    raise TimeoutError("Timed out waiting for background load worker")


def test_gui_loads_3_level_tree_commissions_filters_and_exports(
    qapp: QApplication, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    sales_path = tmp_path / "SALESAN.TXT"
    stock_path = tmp_path / "STOCK.TXT"
    _write_sample_sales(sales_path)
    _write_sample_stock(stock_path)

    monkeypatch.setattr("src.gui.get_app_directory", lambda: tmp_path)
    win = AgedStockWindow()
    _wait_until_loaded(win)

    assert win.error_banner.isHidden()
    assert win.sales_card.badge_label.text() == "Loaded from Folder"
    assert win.stock_card.badge_label.text() == "Loaded from Folder"
    assert win.tree.topLevelItemCount() == 2  # 2 weeks
    assert win.kpi_items[1].text() == "4"
    assert win.kpi_total[1].text() == "R 2,300.00"
    assert win.kpi_commission[1].text() == "R 90.00"
    assert "Credited items removed: 1" in win.footer_label.text()

    # Check 3-level hierarchy: Week -> Rep -> Item
    week1_item = win.tree.topLevelItem(0)
    assert week1_item.childCount() == 2  # Rep 003 and Rep 009
    rep003_item = week1_item.child(0)
    assert rep003_item.text(0) == "Sales Rep: 003"
    assert rep003_item.text(11) == "R 30.00"
    assert rep003_item.childCount() == 2

    # Search filter updates tree, KPIs, and Export button
    win.search_input.setText("CUSTB")
    assert win.tree.topLevelItemCount() == 1
    assert win.kpi_items[1].text() == "1"
    assert win.kpi_total[1].text() == "R 1,200.00"
    assert win.kpi_commission[1].text() == "R 40.00"
    assert win.export_btn.isEnabled()
    assert win.export_btn.text() == "Export Filtered"

    exported_csv = tmp_path / "filtered_report"
    monkeypatch.setattr(
        QFileDialog,
        "getSaveFileName",
        lambda *args, **kwargs: (str(exported_csv), "CSV File (*.csv)"),
    )
    monkeypatch.setattr(QMessageBox, "information", lambda *args, **kwargs: QMessageBox.StandardButton.Ok)
    win._on_export("csv")

    saved_csv = tmp_path / "filtered_report.csv"
    assert saved_csv.is_file()
    df = pd.read_csv(saved_csv, dtype=str)
    assert len(df) == 1
    assert df["Customer Info"].iloc[0] == "CUSTB"
    assert df["Commission"].iloc[0] == "40.0"

    # Zero-match search disables export and shows friendly empty state
    win.search_input.setText("NO_SUCH_CUSTOMER")
    assert win.kpi_items[1].text() == "0"
    assert not win.export_btn.isEnabled()
    assert win.results_stack.currentWidget() is win.empty_label

    # Clear filter and copy an item row (level 3) to clipboard
    win.search_input.clear()
    first_item = win.tree.topLevelItem(0).child(0).child(0)
    win.tree.setCurrentItem(first_item)
    win._copy_selected_row()
    assert first_item.text(0) in qapp.clipboard().text()

    # Raising days threshold updates subtitle and recomputes cleanly
    win.days_spin.setValue(200)
    assert "over 200 days" in win.subtitle_label.text()
    assert win.kpi_items[1].text() == "1"
    assert win.kpi_commission[1].text() == "R 20.00"

    win.close()


def test_gui_missing_and_swapped_files_show_friendly_errors(
    qapp: QApplication, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setattr("src.gui.get_app_directory", lambda: tmp_path)
    win = AgedStockWindow()
    _wait_until_loaded(win)

    assert not win.error_banner.isHidden()
    assert "Missing SALESAN.TXT, STOCK.TXT" in win.error_label.text()
    assert win.sales_card.badge_label.text() == "Not Found"
    assert win.stock_card.badge_label.text() == "Not Found"
    assert not win.export_btn.isEnabled()

    _write_sample_sales(tmp_path / "STOCK.TXT")
    _write_sample_stock(tmp_path / "SALESAN.TXT")
    win.scan_directory(tmp_path)
    _wait_until_loaded(win)

    assert not win.error_banner.isHidden()
    assert win.sales_card.badge_label.text() == "Invalid File"
    assert not win.export_btn.isEnabled()
    win.close()
