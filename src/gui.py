"""PySide6 desktop interface for Aged Stock Checker."""

from __future__ import annotations

from datetime import datetime
from pathlib import Path

import pandas as pd
from PySide6.QtCore import QObject, Qt, QThread, Signal
from PySide6.QtGui import QBrush, QColor, QFont
from PySide6.QtWidgets import (
    QApplication,
    QCheckBox,
    QFileDialog,
    QFrame,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMainWindow,
    QMessageBox,
    QPushButton,
    QSpinBox,
    QTreeWidget,
    QTreeWidgetItem,
    QVBoxLayout,
    QWidget,
)

from src.analyzer import (
    AnalysisResult,
    FinconFileError,
    analyze_aged_stock,
    export_to_csv,
    export_to_excel,
    load_sales_data,
    load_stock_data,
)
from src.paths import discover_fincon_files, get_app_directory

APP_STYLESHEET = """
QMainWindow, QWidget#rootWidget {
    background-color: #f4f6f9;
    color: #1e293b;
    font-family: "Segoe UI", Arial, sans-serif;
    font-size: 13px;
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
QLabel#titleLabel {
    font-size: 18px;
    font-weight: 700;
    color: #0f172a;
}
QLabel#subtitleLabel {
    color: #475569;
    font-size: 12px;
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
QPushButton {
    background-color: #ffffff;
    border: 1px solid #cbd5e1;
    border-radius: 6px;
    padding: 6px 12px;
    color: #1e293b;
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
}
QLineEdit, QSpinBox {
    background-color: #ffffff;
    border: 1px solid #cbd5e1;
    border-radius: 6px;
    padding: 5px 9px;
    color: #0f172a;
}
QLineEdit:focus, QSpinBox:focus {
    border-color: #2563eb;
}
QTreeWidget {
    background-color: #ffffff;
    border: 1px solid #dce3ec;
    border-radius: 8px;
    alternate-background-color: #f8fafc;
    outline: 0;
}
QTreeWidget::item {
    padding: 5px 4px;
}
QHeaderView::section {
    background-color: #eef2f6;
    color: #334155;
    font-weight: 700;
    padding: 7px 8px;
    border: none;
    border-bottom: 1px solid #cbd5e1;
    border-right: 1px solid #e2e8f0;
}
"""


class LoadWorker(QObject):
    """Background worker that parses SALESAN and STOCK without freezing the UI."""

    finished = Signal(object, object, float, float)
    failed = Signal(str)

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

            stock_mtime = self.stock_path.stat().st_mtime
            if (
                self.cached_stock is not None
                and self.cached_stock[0] == self.stock_path
                and self.cached_stock[1] == stock_mtime
            ):
                stock_df = self.cached_stock[2]
            else:
                stock_df = load_stock_data(self.stock_path)

            self.finished.emit(sales_df, stock_df, sales_mtime, stock_mtime)
        except FinconFileError as exc:
            self.failed.emit(str(exc))
        except OSError as exc:
            self.failed.emit(f"Could not access input files: {exc}")
        except Exception as exc:
            self.failed.emit(f"Unexpected error while reading files: {exc}")


class FileStatusCard(QFrame):
    """Displays status, filename, modified timestamp, and a Browse button for one input file."""

    browse_clicked = Signal()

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

    def set_file_state(self, path: Path | None, source_mode: str) -> None:
        """Update card status badge and file metadata."""
        if path is None or not path.is_file():
            self.badge_label.setText("Not Found")
            self.badge_label.setStyleSheet(
                "background-color: #fee2e2; color: #b91c1c; font-weight: 700; "
                "padding: 2px 8px; border-radius: 10px; font-size: 11px;"
            )
            self.detail_label.setText(
                f"{self.expected_name} was not found in this folder. Click Browse to select it."
            )
            self.detail_label.setToolTip("")
            return

        if source_mode == "auto":
            self.badge_label.setText("Loaded from Folder")
            self.badge_label.setStyleSheet(
                "background-color: #dcfce7; color: #15803d; font-weight: 700; "
                "padding: 2px 8px; border-radius: 10px; font-size: 11px;"
            )
        else:
            self.badge_label.setText("Selected via Browse")
            self.badge_label.setStyleSheet(
                "background-color: #dbeafe; color: #1d4ed8; font-weight: 700; "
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


class AgedStockWindow(QMainWindow):
    """Main application window for checking aged Fincon stock sales."""

    COLUMNS = [
        "Week / Invoice No",
        "Item Code",
        "Description",
        "Sales Rep",
        "Customer",
        "Date Purchased",
        "Date Sold",
        "Days in Store",
        "Qty",
        "Sold Price",
    ]

    def __init__(self) -> None:
        super().__init__()
        self.setWindowTitle("Fincon Aged Stock Checker (>120 Days)")
        self.resize(1320, 820)
        self.setMinimumSize(1040, 660)

        self.current_dir: Path = get_app_directory()
        self.sales_path: Path | None = None
        self.stock_path: Path | None = None
        self.sales_mode: str = "auto"
        self.stock_mode: str = "auto"

        self._cached_sales: tuple[Path, float, pd.DataFrame] | None = None
        self._cached_stock: tuple[Path, float, pd.DataFrame] | None = None
        self._current_result: AnalysisResult | None = None

        self._worker_thread: QThread | None = None
        self._worker: LoadWorker | None = None
        self._reload_pending = False

        self._build_ui()
        self.scan_directory(self.current_dir)

    def _build_ui(self) -> None:
        root = QWidget()
        root.setObjectName("rootWidget")
        self.setCentralWidget(root)

        main_layout = QVBoxLayout(root)
        main_layout.setContentsMargins(16, 14, 16, 14)
        main_layout.setSpacing(10)

        # Header + Folder controls
        header_row = QHBoxLayout()
        title_box = QVBoxLayout()
        title_box.setSpacing(2)
        title = QLabel("Aged Stock Sales Checker")
        title.setObjectName("titleLabel")
        subtitle = QLabel(
            "Checks Fincon SALESAN.TXT & STOCK.TXT for stock in store over 120 days, grouped Monday to Sunday."
        )
        subtitle.setObjectName("subtitleLabel")
        title_box.addWidget(title)
        title_box.addWidget(subtitle)

        header_row.addLayout(title_box)
        header_row.addStretch()

        self.folder_label = QLabel()
        self.folder_label.setStyleSheet("color: #475569; font-size: 12px;")
        self.change_folder_btn = QPushButton("Change Folder...")
        self.change_folder_btn.clicked.connect(self._on_change_folder)
        self.reload_btn = QPushButton("Reload from Folder")
        self.reload_btn.clicked.connect(lambda: self.scan_directory(self.current_dir))

        header_row.addWidget(self.folder_label)
        header_row.addSpacing(8)
        header_row.addWidget(self.change_folder_btn)
        header_row.addWidget(self.reload_btn)
        main_layout.addLayout(header_row)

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

        # Controls + KPI strip
        controls_card = QFrame()
        controls_card.setObjectName("card")
        controls_layout = QHBoxLayout(controls_card)
        controls_layout.setContentsMargins(12, 8, 12, 8)
        controls_layout.setSpacing(12)

        days_label = QLabel("In store over (days):")
        days_label.setStyleSheet("font-weight: 600;")
        self.days_spin = QSpinBox()
        self.days_spin.setRange(1, 3650)
        self.days_spin.setValue(120)
        self.days_spin.setFixedWidth(80)
        self.days_spin.valueChanged.connect(self._recompute_analysis)

        self.returns_checkbox = QCheckBox("Include credit notes / returns")
        self.returns_checkbox.stateChanged.connect(self._recompute_analysis)

        self.search_input = QLineEdit()
        self.search_input.setPlaceholderText("Filter by invoice, item code, description, rep, or customer...")
        self.search_input.setClearButtonEnabled(True)
        self.search_input.textChanged.connect(self._render_tree)

        self.expand_all_btn = QPushButton("Expand All")
        self.expand_all_btn.clicked.connect(lambda: self.tree.expandAll())
        self.collapse_all_btn = QPushButton("Collapse All")
        self.collapse_all_btn.clicked.connect(lambda: self.tree.collapseAll())

        self.export_btn = QPushButton("Export Excel / CSV...")
        self.export_btn.setObjectName("primaryButton")
        self.export_btn.setEnabled(False)
        self.export_btn.clicked.connect(self._on_export)

        controls_layout.addWidget(days_label)
        controls_layout.addWidget(self.days_spin)
        controls_layout.addWidget(self.returns_checkbox)
        controls_layout.addWidget(self.search_input, 1)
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
        self.kpi_total = self._make_kpi_card("Total Sold Price")
        for card, _ in (self.kpi_items, self.kpi_weeks, self.kpi_qty, self.kpi_total):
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

        # Weekly grouped results tree
        self.tree = QTreeWidget()
        self.tree.setColumnCount(len(self.COLUMNS))
        self.tree.setHeaderLabels(self.COLUMNS)
        self.tree.setAlternatingRowColors(True)
        self.tree.setRootIsDecorated(True)
        self.tree.setUniformRowHeights(True)

        header = self.tree.header()
        header.setStretchLastSection(False)
        header.setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        header.setSectionResizeMode(1, QHeaderView.ResizeMode.ResizeToContents)
        header.setSectionResizeMode(2, QHeaderView.ResizeMode.Stretch)
        for col in range(3, len(self.COLUMNS)):
            header.setSectionResizeMode(col, QHeaderView.ResizeMode.ResizeToContents)

        main_layout.addWidget(self.tree, 1)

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

        sales_path, stock_path = discover_fincon_files(directory)
        self.sales_path = sales_path
        self.stock_path = stock_path
        self.sales_mode = "auto"
        self.stock_mode = "auto"

        self.sales_card.set_file_state(self.sales_path, self.sales_mode)
        self.stock_card.set_file_state(self.stock_path, self.stock_mode)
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
            self.sales_path = Path(chosen)
            self.sales_mode = "browse"
            self.sales_card.set_file_state(self.sales_path, self.sales_mode)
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
            self.stock_path = Path(chosen)
            self.stock_mode = "browse"
            self.stock_card.set_file_state(self.stock_path, self.stock_mode)
            self._trigger_load_if_ready()

    def _trigger_load_if_ready(self) -> None:
        self._clear_error()
        if self.sales_path is None or self.stock_path is None:
            missing = []
            if self.sales_path is None:
                missing.append("SALESAN.TXT")
            if self.stock_path is None:
                missing.append("STOCK.TXT")
            self._current_result = None
            self.tree.clear()
            self._update_kpis(None)
            self.export_btn.setEnabled(False)
            self._show_error(
                f"Missing {', '.join(missing)} in {self.current_dir}. "
                "Place the file(s) in this folder and click 'Reload from Folder', or use 'Browse...'."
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
            self.footer_label.setText("Reading Fincon files... please wait.")

    def _on_load_finished(
        self,
        sales_df: pd.DataFrame,
        stock_df: pd.DataFrame,
        sales_mtime: float,
        stock_mtime: float,
    ) -> None:
        if self.sales_path is not None:
            self._cached_sales = (self.sales_path, sales_mtime, sales_df)
        if self.stock_path is not None:
            self._cached_stock = (self.stock_path, stock_mtime, stock_df)
        self._clear_error()
        self._recompute_analysis()

    def _on_load_failed(self, message: str) -> None:
        self._current_result = None
        self.tree.clear()
        self._update_kpis(None)
        self.export_btn.setEnabled(False)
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
        if self._reload_pending:
            self._reload_pending = False
            self._trigger_load_if_ready()

    def _recompute_analysis(self) -> None:
        if self._cached_sales is None or self._cached_stock is None:
            return
        sales_df = self._cached_sales[2]
        stock_df = self._cached_stock[2]

        self._current_result = analyze_aged_stock(
            sales_df,
            stock_df,
            min_days=self.days_spin.value(),
            include_returns=self.returns_checkbox.isChecked(),
        )
        self._render_tree()

    def _update_kpis(
        self,
        result: AnalysisResult | None,
        visible_items: int | None = None,
        visible_weeks: int | None = None,
        visible_qty: float | None = None,
        visible_total: float | None = None,
    ) -> None:
        if result is None:
            for _, lbl in (self.kpi_items, self.kpi_weeks, self.kpi_qty, self.kpi_total):
                lbl.setText("—")
            return

        items = visible_items if visible_items is not None else result.stats.aged_sales_count
        weeks = visible_weeks if visible_weeks is not None else result.stats.weeks_count
        qty = visible_qty if visible_qty is not None else result.stats.total_qty
        total = visible_total if visible_total is not None else result.stats.total_sold_price

        self.kpi_items[1].setText(f"{items:,}")
        self.kpi_weeks[1].setText(f"{weeks:,}")
        self.kpi_qty[1].setText(f"{qty:,.2f}" if qty % 1 else f"{int(qty):,}")
        self.kpi_total[1].setText(f"{total:,.2f}")

    def _render_tree(self) -> None:
        self.tree.clear()
        result = self._current_result
        if result is None:
            self._update_kpis(None)
            self.export_btn.setEnabled(False)
            return

        query = self.search_input.text().strip().lower()
        week_bg = QBrush(QColor("#eef2ff"))
        week_fg = QBrush(QColor("#1e293b"))
        bold_font = QFont()
        bold_font.setBold(True)

        visible_items = 0
        visible_weeks = 0
        visible_qty = 0.0
        visible_total = 0.0

        for group in result.weekly_groups:
            rows_df = group.rows
            if query:
                mask = (
                    rows_df["invoice_number"].str.lower().str.contains(query, regex=False)
                    | rows_df["item_number"].str.lower().str.contains(query, regex=False)
                    | rows_df["description"].str.lower().str.contains(query, regex=False)
                    | rows_df["sales_rep"].str.lower().str.contains(query, regex=False)
                    | rows_df["customer_info"].str.lower().str.contains(query, regex=False)
                )
                rows_df = rows_df[mask]
                if rows_df.empty:
                    continue

            group_count = len(rows_df)
            group_qty = float(rows_df["quantity"].sum())
            group_total = float(rows_df["sold_price"].sum())

            visible_weeks += 1
            visible_items += group_count
            visible_qty += group_qty
            visible_total += group_total

            qty_str = f"{group_qty:,.2f}" if group_qty % 1 else f"{int(group_qty):,}"
            week_item = QTreeWidgetItem(
                [
                    group.week_label,
                    "",
                    f"{group_count} aged stock item{'s' if group_count != 1 else ''}",
                    "",
                    "",
                    "",
                    "",
                    "",
                    qty_str,
                    f"{group_total:,.2f}",
                ]
            )
            for col in range(len(self.COLUMNS)):
                week_item.setBackground(col, week_bg)
                week_item.setForeground(col, week_fg)
                week_item.setFont(col, bold_font)
            week_item.setTextAlignment(8, Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
            week_item.setTextAlignment(9, Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)

            for row in rows_df.itertuples(index=False):
                row_qty = f"{row.quantity:,.2f}" if row.quantity % 1 else f"{int(row.quantity):,}"
                child = QTreeWidgetItem(
                    [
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
                    ]
                )
                for right_col in (7, 8, 9):
                    child.setTextAlignment(
                        right_col, Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter
                    )
                if row.days_in_store >= 365:
                    child.setForeground(7, QBrush(QColor("#b45309")))
                week_item.addChild(child)

            self.tree.addTopLevelItem(week_item)
            week_item.setExpanded(True)

        self._update_kpis(result, visible_items, visible_weeks, visible_qty, visible_total)
        self.export_btn.setEnabled(result.stats.aged_sales_count > 0)

        stats = result.stats
        self.footer_label.setText(
            f"Sales lines read: {stats.total_sales_rows:,}  •  "
            f"Matched in stock: {stats.matched_stock_rows:,}  •  "
            f"Unmatched (e.g. buy-outs): {stats.unmatched_rows:,}  •  "
            f"No purchase date (e.g. services): {stats.missing_purchase_date_rows:,}  •  "
            f"Returns excluded: {stats.returns_excluded_rows:,}"
        )

    def _on_export(self) -> None:
        if self._current_result is None or self._current_result.stats.aged_sales_count == 0:
            return

        default_name = f"aged_stock_over_{self.days_spin.value()}_days.xlsx"
        default_path = str(self.current_dir / default_name)
        chosen, selected_filter = QFileDialog.getSaveFileName(
            self,
            "Export Aged Stock Report",
            default_path,
            "Excel Workbook (*.xlsx);;CSV File (*.csv)",
        )
        if not chosen:
            return

        output_path = Path(chosen)
        try:
            if output_path.suffix.lower() == ".csv" or (
                output_path.suffix == "" and "CSV" in selected_filter
            ):
                if output_path.suffix.lower() != ".csv":
                    output_path = output_path.with_suffix(".csv")
                export_to_csv(self._current_result, output_path)
            else:
                if output_path.suffix.lower() != ".xlsx":
                    output_path = output_path.with_suffix(".xlsx")
                export_to_excel(self._current_result, output_path)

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
        """Ensure background thread finishes cleanly before closing."""
        if self._worker_thread is not None and self._worker_thread.isRunning():
            self._worker_thread.quit()
            self._worker_thread.wait(3000)
        super().closeEvent(event)


def run_app() -> int:
    """Launch the Qt application."""
    app = QApplication([])
    app.setStyle("Fusion")
    app.setStyleSheet(APP_STYLESHEET)
    window = AgedStockWindow()
    window.show()
    return app.exec()
