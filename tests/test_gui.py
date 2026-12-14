"""Headless PySide6 GUI tests for AgedStockWindow, theme lock, reallocation, and header filters."""

from __future__ import annotations

import os
import time
from pathlib import Path

import pandas as pd
import pytest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtCore import QCoreApplication, QEventLoop, Qt
from PySide6.QtGui import QColor, QPalette
from PySide6.QtWidgets import QApplication, QFileDialog, QMessageBox

from src.gui import AgedStockWindow, ColumnFilterPopup, apply_light_theme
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


def test_light_theme_overrides_dark_system_palette(
    qapp: QApplication, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    # Simulate an OS Dark Mode palette (white text on black base) before applying app theme
    dark = QPalette()
    dark.setColor(QPalette.ColorRole.Window, QColor("#111111"))
    dark.setColor(QPalette.ColorRole.WindowText, QColor("#ffffff"))
    dark.setColor(QPalette.ColorRole.Base, QColor("#000000"))
    dark.setColor(QPalette.ColorRole.Text, QColor("#ffffff"))
    dark.setColor(QPalette.ColorRole.ButtonText, QColor("#ffffff"))
    qapp.setPalette(dark)

    apply_light_theme(qapp)
    assert qapp.palette().color(QPalette.ColorRole.WindowText) == QColor("#0f172a")
    assert qapp.palette().color(QPalette.ColorRole.Text) == QColor("#0f172a")
    assert qapp.palette().color(QPalette.ColorRole.Base) == QColor("#ffffff")

    _write_sample_sales(tmp_path / "SALESAN.TXT")
    _write_sample_stock(tmp_path / "STOCK.TXT")
    monkeypatch.setattr("src.gui.get_app_directory", lambda: tmp_path)

    win = AgedStockWindow()
    _wait_until_loaded(win)

    # Child row text must explicitly be dark (never white-on-white)
    child = win.tree.topLevelItem(0).child(0).child(0)
    assert child.foreground(0).color() == QColor("#0f172a")
    assert child.foreground(2).color() == QColor("#0f172a")
    win.close()


def test_gui_reallocation_header_filters_sorting_and_removed_widgets(
    qapp: QApplication, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    _write_sample_sales(tmp_path / "SALESAN.TXT")
    _write_sample_stock(tmp_path / "STOCK.TXT")
    monkeypatch.setattr("src.gui.get_app_directory", lambda: tmp_path)
    apply_light_theme(qapp)

    win = AgedStockWindow()
    _wait_until_loaded(win)

    # Header text and days spinbox were removed per requirements
    assert not hasattr(win, "days_spin")
    assert not hasattr(win, "subtitle_label")

    # Rep dropdown is pick-list only and contains file reps + named reps
    assert not win.realloc_rep_combo.isEditable()
    combo_items = [win.realloc_rep_combo.itemText(i) for i in range(win.realloc_rep_combo.count())]
    for expected in ("001", "003", "009", "Liam", "Amanda", "Lesego", "Tebogo"):
        assert expected in combo_items

    # Reallocate invoice using smart leading-zero matching ("261001" -> "00261001") to "Liam"
    win.realloc_invoice_input.setText("261001")
    win.realloc_rep_combo.setCurrentText("Liam")
    win._on_reallocate_invoice()

    assert win.error_banner.isHidden()
    assert not win.reset_realloc_btn.isHidden()
    assert "Reallocated invoices: 1" in win.footer_label.text()

    week1 = win.tree.topLevelItem(0)
    rep_titles = [week1.child(i).text(0) for i in range(week1.childCount())]
    assert "Sales Rep: Liam" in rep_titles

    # Unknown invoice displays friendly error banner
    win.realloc_invoice_input.setText("99999999")
    win._on_reallocate_invoice()
    assert not win.error_banner.isHidden()
    assert "99999999" in win.error_label.text()

    # Header filter popup + sorting
    win._on_sort_requested("sold_price", False)
    assert "▼" in win.tree.headerItem().text(9)

    popup = ColumnFilterPopup(
        "sales_rep",
        "Sales Rep",
        ["001", "003", "009", "Liam"],
        None,
        parent=win,
    )
    # Uncheck everything except "Liam"
    for row in range(popup.list_widget.count()):
        item = popup.list_widget.item(row)
        val = item.data(Qt.ItemDataRole.UserRole)
        item.setCheckState(Qt.CheckState.Checked if val == "Liam" else Qt.CheckState.Unchecked)
    popup.filter_applied.connect(win._on_column_filter_applied)
    popup._on_apply()

    assert "⏷" in win.tree.headerItem().text(3)
    assert win.kpi_items[1].text() == "1"
    assert win.kpi_total[1].text() == "R 575.00"
    assert win.kpi_commission[1].text() == "R 20.00"
    assert win.clear_filters_btn.isEnabled()

    # Export filtered & reallocated data to CSV
    exported_csv = tmp_path / "liam_export"
    monkeypatch.setattr(
        QFileDialog,
        "getSaveFileName",
        lambda *args, **kwargs: (str(exported_csv), "CSV File (*.csv)"),
    )
    monkeypatch.setattr(QMessageBox, "information", lambda *args, **kwargs: QMessageBox.StandardButton.Ok)
    win._on_export("csv")

    df = pd.read_csv(tmp_path / "liam_export.csv", dtype=str)
    assert len(df) == 1
    assert df["Sales Rep"].iloc[0] == "Liam"
    assert df["Invoice Number"].iloc[0] == "00261001"

    # Clear filters and reset reallocations
    win._on_clear_all_filters()
    assert win.kpi_items[1].text() == "4"
    win._on_reset_reallocations()
    assert win.reset_realloc_btn.isHidden()

    # Copy row shortcut helper
    first_item = win.tree.topLevelItem(0).child(0).child(0)
    win.tree.setCurrentItem(first_item)
    win._copy_selected_row()
    assert first_item.text(0) in qapp.clipboard().text()

    win.close()


def test_gui_missing_and_swapped_files_show_friendly_errors(
    qapp: QApplication, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setattr("src.gui.get_app_directory", lambda: tmp_path)
    apply_light_theme(qapp)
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
