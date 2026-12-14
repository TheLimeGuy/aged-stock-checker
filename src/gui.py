"""PySide6 desktop interface for Aged Stock Checker."""

from __future__ import annotations

from datetime import datetime
from pathlib import Path

import pandas as pd
from PySide6.QtCore import QObject, QPoint, QStringListModel, Qt, QThread, Signal
from PySide6.QtGui import QAction, QBrush, QColor, QFont, QKeySequence, QPalette, QShortcut
from PySide6.QtWidgets import (
    QApplication,
    QCheckBox,
    QComboBox,
    QCompleter,
    QFileDialog,
    QFrame,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMainWindow,
    QMenu,
    QMessageBox,
    QPushButton,
    QStackedWidget,
    QTreeWidget,
    QTreeWidgetItem,
    QVBoxLayout,
    QWidget,
    QWidgetAction,
)

from src.analyzer import (
    AnalysisResult,
    FinconFileError,
    NAMED_REPS,
    analyze_aged_stock,
    apply_rep_reallocations,
    export_to_csv,
    export_to_excel,
    filter_and_sort_result,
    get_column_filter_values,
    load_sales_data,
    load_stock_data,
    resolve_invoice_matches,
)
from src.paths import discover_fincon_files, get_app_directory

MIN_AGED_DAYS = 120

APP_STYLESHEET = """
QMainWindow, QWidget, QDialog, QMessageBox {
    background-color: #f4f6f9;
    color: #0f172a;
    font-family: "Segoe UI", Arial, sans-serif;
    font-size: 13px;
}
QLabel {
    background-color: transparent;
    color: #0f172a;
}
QFrame#card {
    background-color: #ffffff;
    border: 1px solid #dce3ec;
    border-radius: 8px;
}
QFrame#errorBanner {
    background-color: #fef2f2;
    border: 1px solid #fca5a5;
    border-radius: 8px;
}
QLabel#cardTitle {
    font-size: 12px;
    font-weight: 700;
    color: #334155;
}
QLabel#kpiValue {
    font-size: 19px;
    font-weight: 700;
    color: #0f172a;
}
QLabel#kpiLabel {
    font-size: 11px;
    color: #64748b;
}
QLabel#emptyStateLabel {
    background-color: #ffffff;
    border: 1px solid #dce3ec;
    border-radius: 8px;
    color: #475569;
    font-size: 14px;
    padding: 32px;
}
QPushButton {
    background-color: #ffffff;
    border: 1px solid #cbd5e1;
    border-radius: 6px;
    padding: 6px 12px;
    color: #0f172a;
    font-weight: 600;
}
QPushButton:hover {
    background-color: #f1f5f9;
    border-color: #94a3b8;
}
QPushButton:disabled {
    background-color: #f8fafc;
    color: #94a3b8;
    border-color: #e2e8f0;
}
QPushButton#primaryButton {
    background-color: #2563eb;
    border: 1px solid #1d4ed8;
    color: #ffffff;
}
QPushButton#primaryButton:hover {
    background-color: #1d4ed8;
}
QPushButton#primaryButton:disabled {
    background-color: #93c5fd;
    border-color: #93c5fd;
    color: #ffffff;
}
QLineEdit, QComboBox {
    background-color: #ffffff;
    border: 1px solid #cbd5e1;
    border-radius: 6px;
    padding: 5px 9px;
    color: #0f172a;
    selection-background-color: #dbeafe;
    selection-color: #0f172a;
}
QLineEdit:focus, QComboBox:focus {
    border-color: #2563eb;
}
QComboBox::drop-down {
    border: none;
    width: 22px;
    background-color: transparent;
}
QComboBox QAbstractItemView, QListWidget {
    background-color: #ffffff;
    color: #0f172a;
    border: 1px solid #cbd5e1;
    selection-background-color: #dbeafe;
    selection-color: #0f172a;
    outline: 0;
}
QListWidget::item {
    color: #0f172a;
    padding: 3px 4px;
}
QCheckBox {
    color: #0f172a;
    background-color: transparent;
}
QMenu {
    background-color: #ffffff;
    color: #0f172a;
    border: 1px solid #cbd5e1;
    padding: 4px;
}
QMenu::item {
    background-color: transparent;
    color: #0f172a;
    padding: 6px 14px;
    border-radius: 4px;
}
QMenu::item:selected {
    background-color: #dbeafe;
    color: #0f172a;
}
QMenu::item:disabled {
    color: #94a3b8;
}
QToolTip {
    background-color: #ffffff;
    color: #0f172a;
    border: 1px solid #cbd5e1;
    padding: 4px 6px;
}
QTreeWidget {
    background-color: #ffffff;
    color: #0f172a;
    border: 1px solid #dce3ec;
    border-radius: 8px;
    alternate-background-color: #f8fafc;
    outline: 0;
}
QTreeWidget::item {
    color: #0f172a;
    padding: 5px 4px;
}
QTreeWidget::item:selected {
    background-color: #dbeafe;
    color: #0f172a;
}
QHeaderView::section {
    background-color: #eef2f6;
    color: #1e293b;
    font-weight: 700;
    padding: 7px 8px;
    border: none;
    border-bottom: 1px solid #cbd5e1;
    border-right: 1px solid #e2e8f0;
}
QHeaderView::section:hover {
    background-color: #e2e8f0;
}
"""

_ORPHANED_THREADS: list[QThread] = []


def apply_light_theme(app: QApplication) -> None:
    """Force an explicit light palette so dark OS themes never cause white-on-white text."""
    app.setStyle("Fusion")
    hints = app.styleHints()
    if hasattr(hints, "setColorScheme"):
        hints.setColorScheme(Qt.ColorScheme.Light)

    palette = QPalette()
    bg = QColor("#f4f6f9")
    base = QColor("#ffffff")
    alt_base = QColor("#f8fafc")
    text = QColor("#0f172a")
    muted = QColor("#94a3b8")
    button = QColor("#ffffff")
    highlight = QColor("#dbeafe")

    for group in (QPalette.ColorGroup.Active, QPalette.ColorGroup.Inactive):
        palette.setColor(group, QPalette.ColorRole.Window, bg)
        palette.setColor(group, QPalette.ColorRole.WindowText, text)
        palette.setColor(group, QPalette.ColorRole.Base, base)
        palette.setColor(group, QPalette.ColorRole.AlternateBase, alt_base)
        palette.setColor(group, QPalette.ColorRole.Text, text)
        palette.setColor(group, QPalette.ColorRole.Button, button)
        palette.setColor(group, QPalette.ColorRole.ButtonText, text)
        palette.setColor(group, QPalette.ColorRole.ToolTipBase, base)
        palette.setColor(group, QPalette.ColorRole.ToolTipText, text)
        palette.setColor(group, QPalette.ColorRole.Highlight, highlight)
        palette.setColor(group, QPalette.ColorRole.HighlightedText, text)
        palette.setColor(group, QPalette.ColorRole.PlaceholderText, QColor("#64748b"))

    palette.setColor(QPalette.ColorGroup.Disabled, QPalette.ColorRole.WindowText, muted)
    palette.setColor(QPalette.ColorGroup.Disabled, QPalette.ColorRole.Text, muted)
    palette.setColor(QPalette.ColorGroup.Disabled, QPalette.ColorRole.ButtonText, muted)
    palette.setColor(QPalette.ColorGroup.Disabled, QPalette.ColorRole.Base, alt_base)

    app.setPalette(palette)
    app.setStyleSheet(APP_STYLESHEET)


class LoadWorker(QObject):
    """Background worker that parses SALESAN and STOCK without freezing the UI."""

    finished = Signal(object, object, object, object, float, float)
    failed = Signal(str, str)

    def __init__(
        self,
        sales_path: Path,
        stock_path: Path,
        cached_sales: tuple[Path, float, pd.DataFrame] | None,
        cached_stock: tuple[Path, float, pd.DataFrame] | None,
    ) -> None:
        super().__init__()
        self.sales_path = sales_path
        self.stock_path = stock_path
        self.cached_sales = cached_sales
        self.cached_stock = cached_stock

    def run(self) -> None:
        """Load stale or changed files and emit DataFrames back to the main thread."""
        current_target = "sales"
        try:
            sales_mtime = self.sales_path.stat().st_mtime
            if (
                self.cached_sales is not None
                and self.cached_sales[0] == self.sales_path
                and self.cached_sales[1] == sales_mtime
            ):
                sales_df = self.cached_sales[2]
            else:
                sales_df = load_sales_data(self.sales_path)

            current_target = "stock"
            stock_mtime = self.stock_path.stat().st_mtime
            if (
                self.cached_stock is not None
                and self.cached_stock[0] == self.stock_path
                and self.cached_stock[1] == stock_mtime
            ):
                stock_df = self.cached_stock[2]
            else:
                stock_df = load_stock_data(self.stock_path)

            self.finished.emit(
                self.sales_path,
                self.stock_path,
                sales_df,
                stock_df,
                sales_mtime,
                stock_mtime,
            )
        except FinconFileError as exc:
            self.failed.emit(current_target, str(exc))
        except OSError as exc:
            self.failed.emit(current_target, f"Could not access input files: {exc}")
        except Exception as exc:
            self.failed.emit(current_target, f"Unexpected error while reading files: {exc}")


class FileStatusCard(QFrame):
    """Displays status, filename, modified timestamp, and a Browse button for one input file."""

    browse_clicked = Signal()

    _BADGE_STYLES = {
        "missing": ("Not Found", "#fee2e2", "#b91c1c"),
        "error": ("Invalid File", "#fee2e2", "#b91c1c"),
        "found": ("Found in Folder", "#e0f2fe", "#0369a1"),
        "auto": ("Loaded from Folder", "#dcfce7", "#15803d"),
        "browse": ("Selected via Browse", "#dbeafe", "#1d4ed8"),
    }

    def __init__(self, title: str, expected_name: str) -> None:
        super().__init__()
        self.setObjectName("card")
        self.expected_name = expected_name

        layout = QVBoxLayout(self)
        layout.setContentsMargins(12, 10, 12, 10)
        layout.setSpacing(6)

        top_row = QHBoxLayout()
        title_label = QLabel(title)
        title_label.setObjectName("cardTitle")
        self.badge_label = QLabel("Checking...")
        self.browse_btn = QPushButton("Browse...")
        self.browse_btn.clicked.connect(self.browse_clicked.emit)

        top_row.addWidget(title_label)
        top_row.addSpacing(8)
        top_row.addWidget(self.badge_label)
        top_row.addStretch()
        top_row.addWidget(self.browse_btn)

        self.detail_label = QLabel(f"Waiting for {expected_name}")
        self.detail_label.setStyleSheet("color: #475569; font-size: 12px;")
        self.detail_label.setWordWrap(True)

        layout.addLayout(top_row)
        layout.addWidget(self.detail_label)

    def set_file_state(self, path: Path | None, state: str) -> None:
        """Update card status badge and file metadata."""
        if path is None or not path.is_file():
            text, bg, fg = self._BADGE_STYLES["missing"]
            self.badge_label.setText(text)
            self.badge_label.setStyleSheet(
                f"background-color: {bg}; color: {fg}; font-weight: 700; "
                "padding: 2px 8px; border-radius: 10px; font-size: 11px;"
            )
            self.detail_label.setText(
                f"{self.expected_name} was not found in this folder. Click Browse to select it."
            )
            self.detail_label.setToolTip("")
            return

        text, bg, fg = self._BADGE_STYLES.get(state, self._BADGE_STYLES["found"])
        self.badge_label.setText(text)
        self.badge_label.setStyleSheet(
            f"background-color: {bg}; color: {fg}; font-weight: 700; "
            "padding: 2px 8px; border-radius: 10px; font-size: 11px;"
        )

        try:
            stat = path.stat()
            modified = datetime.fromtimestamp(stat.st_mtime).strftime("%d %b %Y %H:%M")
            size_kb = stat.st_size / 1024
            size_text = f"{size_kb / 1024:.1f} MB" if size_kb >= 1024 else f"{size_kb:.0f} KB"
            self.detail_label.setText(f"{path.name}  ({size_text} • Modified {modified})")
        except OSError:
            self.detail_label.setText(path.name)
        self.detail_label.setToolTip(str(path))


class ColumnFilterPopup(QMenu):
    """Excel-style sort and multi-select value filter popup for a table header."""

    sort_requested = Signal(str, bool)
    filter_applied = Signal(str, object)

    def __init__(
        self,
        field: str,
        title: str,
        all_values: list[str],
        active_allowed: set[str] | None,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.field = field
        self.all_values = all_values
        self._syncing_select_all = False

        container = QWidget(self)
        container.setMinimumWidth(260)
        layout = QVBoxLayout(container)
        layout.setContentsMargins(10, 10, 10, 10)
        layout.setSpacing(8)

        header_lbl = QLabel(f"{title}")
        header_lbl.setStyleSheet("font-weight: 700; font-size: 13px; color: #0f172a;")
        layout.addWidget(header_lbl)

        sort_row = QHBoxLayout()
        sort_row.setSpacing(6)
        sort_asc_btn = QPushButton("Sort A → Z")
        sort_asc_btn.clicked.connect(lambda: self._trigger_sort(True))
        sort_desc_btn = QPushButton("Sort Z → A")
        sort_desc_btn.clicked.connect(lambda: self._trigger_sort(False))
        sort_row.addWidget(sort_asc_btn, 1)
        sort_row.addWidget(sort_desc_btn, 1)
        layout.addLayout(sort_row)

        self.search_box = QLineEdit()
        self.search_box.setPlaceholderText("Search values...")
        self.search_box.setClearButtonEnabled(True)
        self.search_box.textChanged.connect(self._filter_list)
        layout.addWidget(self.search_box)

        self.select_all_cb = QCheckBox("(Select All)")
        self.select_all_cb.stateChanged.connect(self._on_select_all_changed)
        layout.addWidget(self.select_all_cb)

        self.list_widget = QListWidget()
        self.list_widget.setMaximumHeight(220)
        for val in all_values:
            item = QListWidgetItem(val if val != "" else "(Blank)")
            item.setData(Qt.ItemDataRole.UserRole, val)
            item.setFlags(item.flags() | Qt.ItemFlag.ItemIsUserCheckable)
            checked = active_allowed is None or val in active_allowed
            item.setCheckState(Qt.CheckState.Checked if checked else Qt.CheckState.Unchecked)
            self.list_widget.addItem(item)
        self.list_widget.itemChanged.connect(self._sync_select_all_checkbox)
        layout.addWidget(self.list_widget)
        self._sync_select_all_checkbox()

        btn_row = QHBoxLayout()
        btn_row.setSpacing(6)
        clear_btn = QPushButton("Clear Filter")
        clear_btn.clicked.connect(self._on_clear)
        apply_btn = QPushButton("Apply")
        apply_btn.setObjectName("primaryButton")
        apply_btn.clicked.connect(self._on_apply)
        btn_row.addWidget(clear_btn)
        btn_row.addStretch()
        btn_row.addWidget(apply_btn)
        layout.addLayout(btn_row)

        widget_action = QWidgetAction(self)
        widget_action.setDefaultWidget(container)
        self.addAction(widget_action)

    def _trigger_sort(self, ascending: bool) -> None:
        self.sort_requested.emit(self.field, ascending)
        self.close()

    def _filter_list(self, text: str) -> None:
        needle = text.strip().lower()
        for row in range(self.list_widget.count()):
            item = self.list_widget.item(row)
            val = str(item.data(Qt.ItemDataRole.UserRole))
            item.setHidden(bool(needle) and needle not in val.lower())
        self._sync_select_all_checkbox()

    def _on_select_all_changed(self, state: int) -> None:
        if self._syncing_select_all:
            return
        check_state = (
            Qt.CheckState.Checked if state == Qt.CheckState.Checked.value else Qt.CheckState.Unchecked
        )
        self.list_widget.blockSignals(True)
        for row in range(self.list_widget.count()):
            item = self.list_widget.item(row)
            if not item.isHidden():
                item.setCheckState(check_state)
        self.list_widget.blockSignals(False)

    def _sync_select_all_checkbox(self) -> None:
        visible_items = [
            self.list_widget.item(i)
            for i in range(self.list_widget.count())
            if not self.list_widget.item(i).isHidden()
        ]
        if not visible_items:
            return
        checked_count = sum(
            1 for item in visible_items if item.checkState() == Qt.CheckState.Checked
        )
        self._syncing_select_all = True
        if checked_count == 0:
            self.select_all_cb.setCheckState(Qt.CheckState.Unchecked)
        elif checked_count == len(visible_items):
            self.select_all_cb.setCheckState(Qt.CheckState.Checked)
        else:
            self.select_all_cb.setCheckState(Qt.CheckState.PartiallyChecked)
        self._syncing_select_all = False

    def _on_apply(self) -> None:
        selected = {
            str(self.list_widget.item(i).data(Qt.ItemDataRole.UserRole))
            for i in range(self.list_widget.count())
            if self.list_widget.item(i).checkState() == Qt.CheckState.Checked
        }
        # None means unfiltered (all selected)
        payload = None if len(selected) == len(self.all_values) else selected
        self.filter_applied.emit(self.field, payload)
        self.close()

    def _on_clear(self) -> None:
        self.filter_applied.emit(self.field, None)
        self.close()


class AgedStockWindow(QMainWindow):
    """Main application window for checking aged Fincon stock sales and rep commissions."""

    COLUMNS = [
        "Week / Rep / Invoice",
        "Item Code",
        "Description",
        "Sales Rep",
        "Customer",
        "Date Purchased",
        "Date Sold",
        "Days in Store",
        "Qty",
        "Sold Price",
        "Profit",
        "Commission",
    ]
    COLUMN_FIELDS = [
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
    INITIAL_WIDTHS = {
        0: 235,
        1: 135,
        3: 95,
        4: 95,
        5: 108,
        6: 100,
        7: 100,
        8: 68,
        9: 95,
        10: 95,
        11: 105,
    }

    def __init__(self) -> None:
        super().__init__()
        self.setWindowTitle("Fincon Aged Stock Checker")
        self.resize(1420, 840)
        self.setMinimumSize(1120, 680)

        self.current_dir: Path = get_app_directory()
        self.sales_path: Path | None = None
        self.stock_path: Path | None = None
        self.sales_mode: str = "auto"
        self.stock_mode: str = "auto"

        self._cached_sales: tuple[Path, float, pd.DataFrame] | None = None
        self._cached_stock: tuple[Path, float, pd.DataFrame] | None = None
        self._base_result: AnalysisResult | None = None
        self._current_result: AnalysisResult | None = None
        self._visible_result: AnalysisResult | None = None

        self._reallocations: dict[str, str] = {}
        self._column_filters: dict[str, set[str]] = {}
        self._sort_field: str | None = None
        self._sort_ascending: bool = True

        self._worker_thread: QThread | None = None
        self._worker: LoadWorker | None = None
        self._reload_pending = False
        self._closing = False

        self._build_ui()
        self.scan_directory(self.current_dir)

    def _build_ui(self) -> None:
        root = QWidget()
        root.setObjectName("rootWidget")
        self.setCentralWidget(root)

        main_layout = QVBoxLayout(root)
        main_layout.setContentsMargins(16, 12, 16, 12)
        main_layout.setSpacing(10)

        # Top bar: Invoice Rep Reallocation + Folder controls (no text header)
        top_bar = QFrame()
        top_bar.setObjectName("card")
        top_layout = QHBoxLayout(top_bar)
        top_layout.setContentsMargins(12, 8, 12, 8)
        top_layout.setSpacing(8)

        realloc_label = QLabel("Reallocate Invoice:")
        realloc_label.setStyleSheet("font-weight: 700; color: #334155;")

        self.realloc_invoice_input = QLineEdit()
        self.realloc_invoice_input.setPlaceholderText("Invoice No...")
        self.realloc_invoice_input.setFixedWidth(140)
        self.realloc_invoice_input.returnPressed.connect(self._on_reallocate_invoice)
        self._invoice_completer = QCompleter([], self.realloc_invoice_input)
        self._invoice_completer.setCaseSensitivity(Qt.CaseSensitivity.CaseInsensitive)
        self._invoice_completer.setFilterMode(Qt.MatchFlag.MatchContains)
        self.realloc_invoice_input.setCompleter(self._invoice_completer)

        self.realloc_rep_combo = QComboBox()
        self.realloc_rep_combo.setEditable(False)
        self.realloc_rep_combo.setMinimumWidth(135)
        self._populate_rep_dropdown([])

        self.realloc_btn = QPushButton("Reallocate")
        self.realloc_btn.setObjectName("primaryButton")
        self.realloc_btn.setEnabled(False)
        self.realloc_btn.clicked.connect(self._on_reallocate_invoice)

        self.reset_realloc_btn = QPushButton("Reset")
        self.reset_realloc_btn.setToolTip("Clear session invoice reallocations")
        self.reset_realloc_btn.setVisible(False)
        self.reset_realloc_btn.clicked.connect(self._on_reset_reallocations)

        top_layout.addWidget(realloc_label)
        top_layout.addWidget(self.realloc_invoice_input)
        top_layout.addWidget(self.realloc_rep_combo)
        top_layout.addWidget(self.realloc_btn)
        top_layout.addWidget(self.reset_realloc_btn)
        top_layout.addStretch()

        self.folder_label = QLabel()
        self.folder_label.setStyleSheet("color: #475569; font-size: 12px;")
        self.change_folder_btn = QPushButton("Change Folder...")
        self.change_folder_btn.clicked.connect(self._on_change_folder)
        self.reload_btn = QPushButton("Scan Folder")
        self.reload_btn.setToolTip("Re-scan the current folder for SALESAN.TXT and STOCK.TXT")
        self.reload_btn.clicked.connect(lambda: self.scan_directory(self.current_dir))

        top_layout.addWidget(self.folder_label)
        top_layout.addSpacing(4)
        top_layout.addWidget(self.change_folder_btn)
        top_layout.addWidget(self.reload_btn)
        main_layout.addWidget(top_bar)

        # File cards row
        cards_row = QHBoxLayout()
        cards_row.setSpacing(10)
        self.sales_card = FileStatusCard("Sales Analysis File", "SALESAN.TXT")
        self.sales_card.browse_clicked.connect(self._on_browse_sales)
        self.stock_card = FileStatusCard("Stock Master File", "STOCK.TXT")
        self.stock_card.browse_clicked.connect(self._on_browse_stock)
        cards_row.addWidget(self.sales_card, 1)
        cards_row.addWidget(self.stock_card, 1)
        main_layout.addLayout(cards_row)

        # Filter & Export toolbar (no days spinbox)
        controls_card = QFrame()
        controls_card.setObjectName("card")
        controls_layout = QHBoxLayout(controls_card)
        controls_layout.setContentsMargins(12, 8, 12, 8)
        controls_layout.setSpacing(10)

        self.search_input = QLineEdit()
        self.search_input.setPlaceholderText(
            "Filter by invoice, item code, description, rep, or customer...  (Click any column header to sort/filter)"
        )
        self.search_input.setClearButtonEnabled(True)
        self.search_input.textChanged.connect(self._render_tree)

        self.clear_filters_btn = QPushButton("Clear Filters")
        self.clear_filters_btn.setEnabled(False)
        self.clear_filters_btn.clicked.connect(self._on_clear_all_filters)

        self.expand_all_btn = QPushButton("Expand All")
        self.expand_all_btn.setEnabled(False)
        self.expand_all_btn.clicked.connect(lambda: self.tree.expandAll())
        self.collapse_all_btn = QPushButton("Collapse All")
        self.collapse_all_btn.setEnabled(False)
        self.collapse_all_btn.clicked.connect(lambda: self.tree.collapseAll())

        self.export_btn = QPushButton("Export")
        self.export_btn.setObjectName("primaryButton")
        self.export_btn.setEnabled(False)
        export_menu = QMenu(self.export_btn)
        excel_action = QAction("Export to Excel (.xlsx)...", export_menu)
        excel_action.triggered.connect(lambda: self._on_export("xlsx"))
        csv_action = QAction("Export to CSV (.csv)...", export_menu)
        csv_action.triggered.connect(lambda: self._on_export("csv"))
        export_menu.addAction(excel_action)
        export_menu.addAction(csv_action)
        self.export_btn.setMenu(export_menu)

        controls_layout.addWidget(self.search_input, 1)
        controls_layout.addWidget(self.clear_filters_btn)
        controls_layout.addWidget(self.expand_all_btn)
        controls_layout.addWidget(self.collapse_all_btn)
        controls_layout.addWidget(self.export_btn)
        main_layout.addWidget(controls_card)

        # KPI cards row
        kpi_row = QHBoxLayout()
        kpi_row.setSpacing(10)
        self.kpi_items = self._make_kpi_card("Aged Sales Lines")
        self.kpi_weeks = self._make_kpi_card("Weeks (Mon–Sun)")
        self.kpi_qty = self._make_kpi_card("Total Qty Sold")
        self.kpi_total = self._make_kpi_card("Total Sold (Incl. VAT)")
        self.kpi_commission = self._make_kpi_card("Total Commission")
        for card, _ in (
            self.kpi_items,
            self.kpi_weeks,
            self.kpi_qty,
            self.kpi_total,
            self.kpi_commission,
        ):
            kpi_row.addWidget(card, 1)
        main_layout.addLayout(kpi_row)

        # Error / notice banner
        self.error_banner = QFrame()
        self.error_banner.setObjectName("errorBanner")
        error_layout = QHBoxLayout(self.error_banner)
        error_layout.setContentsMargins(12, 8, 12, 8)
        self.error_label = QLabel()
        self.error_label.setStyleSheet("color: #991b1b; font-weight: 600;")
        self.error_label.setWordWrap(True)
        error_layout.addWidget(self.error_label)
        self.error_banner.hide()
        main_layout.addWidget(self.error_banner)

        # Weekly -> Rep grouped results tree + empty state stack
        self.results_stack = QStackedWidget()
        self.tree = QTreeWidget()
        self.tree.setColumnCount(len(self.COLUMNS))
        self.tree.setHeaderLabels(self.COLUMNS)
        self.tree.setAlternatingRowColors(True)
        self.tree.setRootIsDecorated(True)
        self.tree.setUniformRowHeights(True)
        self.tree.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.tree.customContextMenuRequested.connect(self._on_tree_context_menu)

        header = self.tree.header()
        header.setStretchLastSection(False)
        header.setSectionsClickable(True)
        header.sectionClicked.connect(self._on_header_clicked)
        for col in range(len(self.COLUMNS)):
            if col == 2:
                header.setSectionResizeMode(col, QHeaderView.ResizeMode.Stretch)
            else:
                header.setSectionResizeMode(col, QHeaderView.ResizeMode.Interactive)
                if col in self.INITIAL_WIDTHS:
                    self.tree.setColumnWidth(col, self.INITIAL_WIDTHS[col])

        self.empty_label = QLabel("Load SALESAN.TXT and STOCK.TXT to view aged stock sales.")
        self.empty_label.setObjectName("emptyStateLabel")
        self.empty_label.setAlignment(Qt.AlignmentFlag.AlignCenter)

        self.results_stack.addWidget(self.tree)
        self.results_stack.addWidget(self.empty_label)
        self.results_stack.setCurrentWidget(self.empty_label)
        main_layout.addWidget(self.results_stack, 1)

        copy_shortcut = QShortcut(QKeySequence.StandardKey.Copy, self.tree)
        copy_shortcut.activated.connect(self._copy_selected_row)

        # Footer status
        self.footer_label = QLabel("Ready")
        self.footer_label.setStyleSheet("color: #64748b; font-size: 12px;")
        main_layout.addWidget(self.footer_label)

    def _make_kpi_card(self, label_text: str) -> tuple[QFrame, QLabel]:
        card = QFrame()
        card.setObjectName("card")
        layout = QVBoxLayout(card)
        layout.setContentsMargins(12, 8, 12, 8)
        layout.setSpacing(2)
        value_label = QLabel("—")
        value_label.setObjectName("kpiValue")
        title_label = QLabel(label_text)
        title_label.setObjectName("kpiLabel")
        layout.addWidget(value_label)
        layout.addWidget(title_label)
        return card, value_label

    def _populate_rep_dropdown(self, file_reps: list[str]) -> None:
        current_text = self.realloc_rep_combo.currentText()
        ordered: list[str] = []
        seen: set[str] = set()
        for rep in sorted({r.strip() for r in file_reps if r.strip()}, key=str.casefold):
            if rep not in seen:
                ordered.append(rep)
                seen.add(rep)
        for named in NAMED_REPS:
            if named not in seen:
                ordered.append(named)
                seen.add(named)

        self.realloc_rep_combo.clear()
        self.realloc_rep_combo.addItems(ordered)
        if current_text and current_text in ordered:
            self.realloc_rep_combo.setCurrentText(current_text)

    def _update_header_labels(self) -> None:
        labels: list[str] = []
        for idx, base_title in enumerate(self.COLUMNS):
            field = self.COLUMN_FIELDS[idx]
            suffix = ""
            if self._sort_field == field:
                suffix += " ▲" if self._sort_ascending else " ▼"
            if field in self._column_filters:
                suffix += " ⏷"
            labels.append(f"{base_title}{suffix}")
        self.tree.setHeaderLabels(labels)

    def _show_error(self, message: str) -> None:
        self.error_label.setText(message)
        self.error_banner.show()

    def _clear_error(self) -> None:
        self.error_banner.hide()
        self.error_label.clear()

    def scan_directory(self, directory: Path) -> None:
        """Look for SALESAN.TXT and STOCK.TXT in `directory` and load if both exist."""
        self.current_dir = directory
        self.folder_label.setText(f"Folder: {directory}")
        self.folder_label.setToolTip(str(directory))

        self._reallocations.clear()
        self._column_filters.clear()
        self._sort_field = None
        self.reset_realloc_btn.setVisible(False)

        sales_path, stock_path = discover_fincon_files(directory)
        self.sales_path = sales_path
        self.stock_path = stock_path
        self.sales_mode = "auto"
        self.stock_mode = "auto"

        self.sales_card.set_file_state(self.sales_path, "found" if sales_path else "missing")
        self.stock_card.set_file_state(self.stock_path, "found" if stock_path else "missing")
        self._trigger_load_if_ready()

    def _on_change_folder(self) -> None:
        chosen = QFileDialog.getExistingDirectory(
            self,
            "Select Folder Containing SALESAN.TXT and STOCK.TXT",
            str(self.current_dir),
        )
        if chosen:
            self.scan_directory(Path(chosen))

    def _on_browse_sales(self) -> None:
        start_dir = str(self.sales_path.parent if self.sales_path else self.current_dir)
        chosen, _ = QFileDialog.getOpenFileName(
            self,
            "Select Fincon Sales Analysis File (SALESAN.TXT)",
            start_dir,
            "Fincon Text / CSV Files (*.txt *.TXT *.csv);;All Files (*)",
        )
        if chosen:
            self._reallocations.clear()
            self._column_filters.clear()
            self._sort_field = None
            self.reset_realloc_btn.setVisible(False)
            self.sales_path = Path(chosen)
            self.sales_mode = "browse"
            self.sales_card.set_file_state(self.sales_path, "browse")
            self._trigger_load_if_ready()

    def _on_browse_stock(self) -> None:
        start_dir = str(self.stock_path.parent if self.stock_path else self.current_dir)
        chosen, _ = QFileDialog.getOpenFileName(
            self,
            "Select Fincon Stock Master File (STOCK.TXT)",
            start_dir,
            "Fincon Text / CSV Files (*.txt *.TXT *.csv);;All Files (*)",
        )
        if chosen:
            self._column_filters.clear()
            self._sort_field = None
            self.stock_path = Path(chosen)
            self.stock_mode = "browse"
            self.stock_card.set_file_state(self.stock_path, "browse")
            self._trigger_load_if_ready()

    def _trigger_load_if_ready(self) -> None:
        self._clear_error()
        if self.sales_path is None or self.stock_path is None:
            missing = []
            if self.sales_path is None:
                missing.append("SALESAN.TXT")
            if self.stock_path is None:
                missing.append("STOCK.TXT")
            self._base_result = None
            self._current_result = None
            self._visible_result = None
            self.tree.clear()
            self._update_kpis(None)
            self.realloc_btn.setEnabled(False)
            self.export_btn.setEnabled(False)
            self.expand_all_btn.setEnabled(False)
            self.collapse_all_btn.setEnabled(False)
            self.clear_filters_btn.setEnabled(False)
            self.empty_label.setText(
                f"Waiting for {', '.join(missing)}.\n"
                "Place the file(s) in this folder and click 'Scan Folder', or click 'Browse...'."
            )
            self.results_stack.setCurrentWidget(self.empty_label)
            self._show_error(
                f"Missing {', '.join(missing)} in {self.current_dir}. "
                "Place the file(s) in this folder and click 'Scan Folder', or use 'Browse...'."
            )
            self.footer_label.setText("Waiting for both Fincon input files.")
            return

        if self._worker_thread is not None and self._worker_thread.isRunning():
            self._reload_pending = True
            return

        self._set_loading_state(True)
        self._worker_thread = QThread(self)
        self._worker = LoadWorker(
            self.sales_path,
            self.stock_path,
            self._cached_sales,
            self._cached_stock,
        )
        self._worker.moveToThread(self._worker_thread)
        self._worker_thread.started.connect(self._worker.run)
        self._worker.finished.connect(self._on_load_finished)
        self._worker.failed.connect(self._on_load_failed)
        self._worker.finished.connect(self._worker_thread.quit)
        self._worker.failed.connect(self._worker_thread.quit)
        self._worker_thread.finished.connect(self._on_thread_cleaned)
        self._worker_thread.start()

    def _set_loading_state(self, loading: bool) -> None:
        self.reload_btn.setEnabled(not loading)
        self.change_folder_btn.setEnabled(not loading)
        self.sales_card.browse_btn.setEnabled(not loading)
        self.stock_card.browse_btn.setEnabled(not loading)
        if loading:
            self.export_btn.setEnabled(False)
            self.realloc_btn.setEnabled(False)
            self.footer_label.setText("Reading Fincon files... please wait.")

    def _on_load_finished(
        self,
        sales_path: Path,
        stock_path: Path,
        sales_df: pd.DataFrame,
        stock_df: pd.DataFrame,
        sales_mtime: float,
        stock_mtime: float,
    ) -> None:
        if self._closing:
            return
        self._cached_sales = (sales_path, sales_mtime, sales_df)
        self._cached_stock = (stock_path, stock_mtime, stock_df)

        if self.sales_path == sales_path:
            self.sales_card.set_file_state(sales_path, self.sales_mode)
        if self.stock_path == stock_path:
            self.stock_card.set_file_state(stock_path, self.stock_mode)

        file_reps = sales_df["REP"].dropna().astype(str).tolist() if "REP" in sales_df.columns else []
        self._populate_rep_dropdown(file_reps)

        self._clear_error()
        self._recompute_analysis()

    def _on_load_failed(self, target: str, message: str) -> None:
        if self._closing:
            return
        self._base_result = None
        self._current_result = None
        self._visible_result = None
        self.tree.clear()
        self._update_kpis(None)
        self.realloc_btn.setEnabled(False)
        self.export_btn.setEnabled(False)
        self.expand_all_btn.setEnabled(False)
        self.collapse_all_btn.setEnabled(False)
        self.clear_filters_btn.setEnabled(False)

        if target == "sales" and self.sales_path is not None:
            self.sales_card.set_file_state(self.sales_path, "error")
        elif target == "stock" and self.stock_path is not None:
            self.stock_card.set_file_state(self.stock_path, "error")

        self.empty_label.setText("Could not load the selected file(s). See details above.")
        self.results_stack.setCurrentWidget(self.empty_label)
        self._show_error(message)
        self.footer_label.setText("Error reading input file(s).")

    def _on_thread_cleaned(self) -> None:
        if self._worker is not None:
            self._worker.deleteLater()
            self._worker = None
        if self._worker_thread is not None:
            self._worker_thread.deleteLater()
            self._worker_thread = None
        self._set_loading_state(False)
        if self._reload_pending and not self._closing:
            self._reload_pending = False
            self._trigger_load_if_ready()

    def _recompute_analysis(self) -> None:
        if self._cached_sales is None or self._cached_stock is None:
            return
        if self.sales_path != self._cached_sales[0] or self.stock_path != self._cached_stock[0]:
            return

        self._base_result = analyze_aged_stock(
            self._cached_sales[2],
            self._cached_stock[2],
            min_days=MIN_AGED_DAYS,
        )
        invoices = (
            sorted(set(self._base_result.dataframe["invoice_number"].astype(str).tolist()))
            if not self._base_result.dataframe.empty
            else []
        )
        self._invoice_completer.setModel(QStringListModel(invoices, self._invoice_completer))
        self.realloc_btn.setEnabled(bool(invoices))

        self._apply_reallocations_and_render()

    def _apply_reallocations_and_render(self) -> None:
        if self._base_result is None:
            return
        self._current_result = apply_rep_reallocations(self._base_result, self._reallocations)
        self.reset_realloc_btn.setVisible(bool(self._reallocations))
        self._render_tree()

    def _on_reallocate_invoice(self) -> None:
        if self._base_result is None:
            return
        query = self.realloc_invoice_input.text().strip()
        if not query:
            self._show_error("Enter an invoice number to reallocate.")
            return

        matches = resolve_invoice_matches(self._base_result, query)
        if not matches:
            self._show_error(
                f"Invoice '{query}' was not found in the current aged stock list (>120 days)."
            )
            return

        target_rep = self.realloc_rep_combo.currentText().strip()
        if not target_rep:
            return

        for invoice_no in matches:
            self._reallocations[invoice_no] = target_rep

        self._clear_error()
        self.realloc_invoice_input.clear()
        self._apply_reallocations_and_render()

    def _on_reset_reallocations(self) -> None:
        self._reallocations.clear()
        self._clear_error()
        self._apply_reallocations_and_render()

    def _on_header_clicked(self, logical_index: int) -> None:
        if self._current_result is None or self._current_result.dataframe.empty:
            return
        if logical_index < 0 or logical_index >= len(self.COLUMN_FIELDS):
            return

        field = self.COLUMN_FIELDS[logical_index]
        title = self.COLUMNS[logical_index]
        all_values = get_column_filter_values(self._current_result, field)
        active_allowed = self._column_filters.get(field)

        popup = ColumnFilterPopup(field, title, all_values, active_allowed, parent=self)
        popup.sort_requested.connect(self._on_sort_requested)
        popup.filter_applied.connect(self._on_column_filter_applied)

        header = self.tree.header()
        x_pos = header.sectionViewportPosition(logical_index)
        global_pos = header.mapToGlobal(QPoint(x_pos, header.height()))
        popup.exec(global_pos)

    def _on_sort_requested(self, field: str, ascending: bool) -> None:
        self._sort_field = field
        self._sort_ascending = ascending
        self._render_tree()

    def _on_column_filter_applied(self, field: str, allowed_values: object) -> None:
        if allowed_values is None:
            self._column_filters.pop(field, None)
        else:
            self._column_filters[field] = set(allowed_values)
        self._render_tree()

    def _on_clear_all_filters(self) -> None:
        self._column_filters.clear()
        self._sort_field = None
        self.search_input.blockSignals(True)
        self.search_input.clear()
        self.search_input.blockSignals(False)
        self._render_tree()

    def _update_kpis(self, result: AnalysisResult | None) -> None:
        if result is None:
            for _, lbl in (
                self.kpi_items,
                self.kpi_weeks,
                self.kpi_qty,
                self.kpi_total,
                self.kpi_commission,
            ):
                lbl.setText("—")
            return

        stats = result.stats
        self.kpi_items[1].setText(f"{stats.aged_sales_count:,}")
        self.kpi_weeks[1].setText(f"{stats.weeks_count:,}")
        self.kpi_qty[1].setText(
            f"{stats.total_qty:,.2f}" if stats.total_qty % 1 else f"{int(stats.total_qty):,}"
        )
        self.kpi_total[1].setText(f"R {stats.total_sold_price:,.2f}")
        self.kpi_commission[1].setText(f"R {stats.total_commission:,.2f}")

    def _style_group_row(
        self,
        item: QTreeWidgetItem,
        bg_color: QBrush,
        fg_color: QBrush,
        font: QFont,
    ) -> None:
        for col in range(len(self.COLUMNS)):
            item.setBackground(col, bg_color)
            item.setForeground(col, fg_color)
            item.setFont(col, font)
        for right_col in (8, 9, 10, 11):
            item.setTextAlignment(right_col, Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)

    def _render_tree(self) -> None:
        self.tree.clear()
        self._update_header_labels()

        if self._current_result is None:
            self._visible_result = None
            self._update_kpis(None)
            self.export_btn.setEnabled(False)
            self.expand_all_btn.setEnabled(False)
            self.collapse_all_btn.setEnabled(False)
            self.clear_filters_btn.setEnabled(False)
            return

        query = self.search_input.text().strip()
        visible = filter_and_sort_result(
            self._current_result,
            query=query,
            column_filters=self._column_filters,
            sort_field=self._sort_field,
            sort_ascending=self._sort_ascending,
        )
        self._visible_result = visible

        week_bg = QBrush(QColor("#eef2ff"))
        rep_bg = QBrush(QColor("#ecfdf5"))
        dark_fg = QBrush(QColor("#0f172a"))
        bold_font = QFont()
        bold_font.setBold(True)

        for group in visible.weekly_groups:
            qty_str = (
                f"{group.total_qty:,.2f}" if group.total_qty % 1 else f"{int(group.total_qty):,}"
            )
            rep_count = len(group.rep_groups)
            week_item = QTreeWidgetItem(
                [
                    group.week_label,
                    "",
                    (
                        f"{group.item_count} item{'s' if group.item_count != 1 else ''} • "
                        f"{rep_count} rep{'s' if rep_count != 1 else ''}"
                    ),
                    "",
                    "",
                    "",
                    "",
                    "",
                    qty_str,
                    f"{group.total_sold_price:,.2f}",
                    f"{group.total_profit:,.2f}",
                    f"R {group.total_commission:,.2f}",
                ]
            )
            self._style_group_row(week_item, week_bg, dark_fg, bold_font)

            for rep_group in group.rep_groups:
                rep_qty_str = (
                    f"{rep_group.total_qty:,.2f}"
                    if rep_group.total_qty % 1
                    else f"{int(rep_group.total_qty):,}"
                )
                rep_item = QTreeWidgetItem(
                    [
                        f"Sales Rep: {rep_group.sales_rep}",
                        "",
                        f"{rep_group.item_count} aged item{'s' if rep_group.item_count != 1 else ''}",
                        rep_group.sales_rep,
                        "",
                        "",
                        "",
                        "",
                        rep_qty_str,
                        f"{rep_group.total_sold_price:,.2f}",
                        f"{rep_group.total_profit:,.2f}",
                        f"R {rep_group.total_commission:,.2f}",
                    ]
                )
                self._style_group_row(rep_item, rep_bg, dark_fg, bold_font)

                for row in rep_group.rows.itertuples(index=False):
                    row_qty = f"{row.quantity:,.2f}" if row.quantity % 1 else f"{int(row.quantity):,}"
                    values = [
                        str(row.invoice_number),
                        str(row.item_number),
                        str(row.description),
                        str(row.sales_rep),
                        str(row.customer_info),
                        row.date_purchased.strftime("%d/%m/%Y"),
                        row.date_sold.strftime("%d/%m/%Y"),
                        str(row.days_in_store),
                        row_qty,
                        f"{row.sold_price:,.2f}",
                        f"{row.profit:,.2f}",
                        f"R {row.commission:,.2f}",
                    ]
                    child = QTreeWidgetItem(values)
                    for col_idx, val in enumerate(values):
                        child.setToolTip(col_idx, val)
                        child.setForeground(col_idx, dark_fg)
                    for right_col in (7, 8, 9, 10, 11):
                        child.setTextAlignment(
                            right_col, Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter
                        )
                    if row.days_in_store >= 365:
                        child.setForeground(7, QBrush(QColor("#b45309")))
                    if row.commission > 0:
                        child.setForeground(11, QBrush(QColor("#15803d")))
                    rep_item.addChild(child)

                week_item.addChild(rep_item)
                rep_item.setExpanded(True)

            self.tree.addTopLevelItem(week_item)
            week_item.setExpanded(True)

        self._update_kpis(visible)
        has_rows = visible.stats.aged_sales_count > 0
        has_active_filters = bool(query) or bool(self._column_filters) or (self._sort_field is not None)
        self.clear_filters_btn.setEnabled(has_active_filters)
        self.export_btn.setEnabled(has_rows)
        self.export_btn.setText("Export Filtered" if (query or self._column_filters) else "Export")
        self.expand_all_btn.setEnabled(has_rows)
        self.collapse_all_btn.setEnabled(has_rows)

        if has_rows:
            self.results_stack.setCurrentWidget(self.tree)
        else:
            if (query or self._column_filters) and self._current_result.stats.aged_sales_count > 0:
                self.empty_label.setText(
                    "No aged stock sales match your active filter(s).\n"
                    "Click 'Clear Filters' to show all rows."
                )
            else:
                self.empty_label.setText(
                    f"No stock sales found where stock was in the store over {MIN_AGED_DAYS} days."
                )
            self.results_stack.setCurrentWidget(self.empty_label)

        stats = visible.stats
        realloc_note = (
            f"  •  Reallocated invoices: {len(self._reallocations)}"
            if self._reallocations
            else ""
        )
        self.footer_label.setText(
            f"Sales lines read: {stats.total_sales_rows:,}  •  "
            f"Matched in stock: {stats.matched_stock_rows:,}  •  "
            f"Unmatched (buy-outs): {stats.unmatched_rows:,}  •  "
            f"Non-stock (type 1/2): {stats.non_stock_excluded_rows:,}  •  "
            f"Credited items removed: {stats.credited_items_removed:,}"
            f"{realloc_note}"
        )

    def _on_tree_context_menu(self, position) -> None:
        item = self.tree.itemAt(position)
        if item is None:
            return
        col = self.tree.columnAt(position.x())
        menu = QMenu(self.tree)

        cell_text = item.text(col) if col >= 0 else ""
        if cell_text:
            copy_cell = QAction(f"Copy '{cell_text[:40]}'", menu)
            copy_cell.triggered.connect(lambda: QApplication.clipboard().setText(cell_text))
            menu.addAction(copy_cell)

        copy_row = QAction("Copy Row (Tab-separated)", menu)
        copy_row.triggered.connect(lambda: self._copy_item_row(item))
        menu.addAction(copy_row)

        if item.parent() is not None and item.parent().parent() is not None and item.text(0):
            inv_no = item.text(0)
            copy_inv = QAction(f"Copy Invoice No ({inv_no})", menu)
            copy_inv.triggered.connect(lambda: QApplication.clipboard().setText(inv_no))
            menu.addAction(copy_inv)

            realloc_act = QAction(f"Reallocate Invoice {inv_no}...", menu)
            realloc_act.triggered.connect(lambda: self._prefill_reallocation(inv_no))
            menu.addAction(realloc_act)

        menu.exec(self.tree.viewport().mapToGlobal(position))

    def _prefill_reallocation(self, invoice_no: str) -> None:
        self.realloc_invoice_input.setText(invoice_no)
        self.realloc_rep_combo.setFocus()

    def _copy_selected_row(self) -> None:
        item = self.tree.currentItem()
        if item is not None:
            self._copy_item_row(item)

    def _copy_item_row(self, item: QTreeWidgetItem) -> None:
        row_text = "\t".join(item.text(col) for col in range(len(self.COLUMNS)))
        QApplication.clipboard().setText(row_text)

    def _on_export(self, fmt: str) -> None:
        target_result = self._visible_result
        if target_result is None or target_result.stats.aged_sales_count == 0:
            return

        ext = ".csv" if fmt == "csv" else ".xlsx"
        file_filter = "CSV File (*.csv)" if fmt == "csv" else "Excel Workbook (*.xlsx)"
        suffix = "_filtered" if (self.search_input.text().strip() or self._column_filters) else ""
        default_name = f"aged_stock_over_{MIN_AGED_DAYS}_days{suffix}{ext}"
        default_path = str(self.current_dir / default_name)

        chosen, _ = QFileDialog.getSaveFileName(
            self,
            "Export Aged Stock Report",
            default_path,
            file_filter,
        )
        if not chosen:
            return

        output_path = Path(chosen)
        if output_path.suffix.lower() != ext:
            output_path = Path(f"{output_path}{ext}")

        try:
            if fmt == "csv":
                export_to_csv(target_result, output_path)
            else:
                export_to_excel(target_result, output_path)

            QMessageBox.information(
                self,
                "Export Complete",
                f"Report saved successfully to:\n{output_path}",
            )
        except Exception as exc:
            QMessageBox.critical(
                self,
                "Export Failed",
                f"Could not save report:\n{exc}\n\n(If the file is open in Excel, close it and try again.)",
            )

    def closeEvent(self, event) -> None:  # noqa: N802
        """Ensure background thread detaches or finishes safely before closing."""
        self._closing = True
        if self._worker_thread is not None and self._worker_thread.isRunning():
            thread = self._worker_thread
            worker = self._worker
            if worker is not None:
                for sig, slot in (
                    (worker.finished, self._on_load_finished),
                    (worker.failed, self._on_load_failed),
                ):
                    try:
                        sig.disconnect(slot)
                    except RuntimeError:
                        pass
            try:
                thread.finished.disconnect(self._on_thread_cleaned)
            except RuntimeError:
                pass
            thread.quit()
            if not thread.wait(300):
                thread.setParent(None)
                _ORPHANED_THREADS.append(thread)
                if worker is not None:
                    thread.finished.connect(worker.deleteLater)
                thread.finished.connect(thread.deleteLater)
                thread.finished.connect(
                    lambda t=thread: _ORPHANED_THREADS.remove(t) if t in _ORPHANED_THREADS else None
                )
                self._worker_thread = None
                self._worker = None
        super().closeEvent(event)


def run_app() -> int:
    """Launch the Qt application with a locked light theme."""
    app = QApplication([])
    apply_light_theme(app)
    window = AgedStockWindow()
    window.show()
    return app.exec()
