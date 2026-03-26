#!/usr/bin/env python3
"""PyQt UI: pick a year, scrape Transit catalog, append rows to output/result.csv."""

from __future__ import annotations

import os
import sys
from datetime import datetime
from pathlib import Path

from PyQt6.QtCore import Qt, QThread, QTimer, pyqtSignal
from PyQt6.QtGui import QColor, QFont, QPalette
from PyQt6.QtWidgets import (
    QApplication,
    QComboBox,
    QFrame,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QMainWindow,
    QMessageBox,
    QPlainTextEdit,
    QPushButton,
    QSizePolicy,
    QVBoxLayout,
    QWidget,
    QListWidget,
)

from dotenv import load_dotenv

from scrape_transit_catalog import (
    CatalogCsvWriter,
    TransitScraper,
    build_session,
    count_rows_by_year,
    ensure_dir,
    fetch_catalog_years,
)

PROJECT_ROOT = Path(__file__).resolve().parent
OUTPUT_DIR = PROJECT_ROOT / "output"
RESULT_CSV = OUTPUT_DIR / "result.csv"
LOG_FILE = OUTPUT_DIR / "log.txt"

# —— Luxury dark theme (Qt Style Sheets) ——
LUXURY_STYLESHEET = """
/* Base */
QWidget {
    font-family: "Segoe UI", "Segoe UI Variable Display", system-ui, sans-serif;
    font-size: 13px;
    color: #E6E4E0;
    background-color: transparent;
}

QMainWindow, QWidget#rootSurface {
    background-color: #0C0C0E;
}

/* Headline area */
QFrame#heroFrame {
    background-color: transparent;
    border: none;
    border-bottom: 1px solid #2A2830;
    padding-bottom: 4px;
    margin-bottom: 4px;
}

QLabel#appTitle {
    font-family: "Segoe UI", "Segoe UI Variable Display", system-ui, sans-serif;
    font-size: 22px;
    font-weight: 600;
    letter-spacing: 0.5px;
    color: #F2EFE8;
    background: transparent;
}

QLabel#appSubtitle {
    font-size: 12px;
    color: #8A8780;
    letter-spacing: 0.35px;
    background: transparent;
    margin-top: 2px;
}

QLabel#sectionHint {
    font-size: 12px;
    color: #9C988F;
    background: transparent;
    margin-top: 8px;
    margin-bottom: 4px;
}

QLabel#fieldLabel {
    font-size: 11px;
    font-weight: 600;
    text-transform: uppercase;
    letter-spacing: 1.1px;
    color: #B8A882;
    background: transparent;
    margin-top: 12px;
    margin-bottom: 6px;
}

/* Group boxes */
QGroupBox {
    font-size: 11px;
    font-weight: 600;
    letter-spacing: 0.8px;
    color: #D4C4A8;
    border: 1px solid #34323C;
    border-radius: 12px;
    margin-top: 14px;
    padding: 18px 12px 12px 12px;
    background-color: #141418;
}

QGroupBox::title {
    subcontrol-origin: margin;
    subcontrol-position: top left;
    left: 14px;
    padding: 0 10px;
    background-color: #0C0C0E;
    color: #C9A962;
}

/* Combo */
QComboBox {
    min-height: 38px;
    padding: 8px 36px 8px 14px;
    border: 1px solid #3D3A45;
    border-radius: 10px;
    background-color: #1A191E;
    color: #F0EDE6;
    selection-background-color: #3D3428;
}

QComboBox:hover {
    border-color: #6B5E48;
    background-color: #1E1D22;
}

QComboBox:focus {
    border-color: #C9A962;
}

QComboBox::drop-down {
    subcontrol-origin: padding;
    subcontrol-position: top right;
    width: 34px;
    border-left: 1px solid #2E2C34;
    border-top-right-radius: 10px;
    border-bottom-right-radius: 10px;
    background: #16151A;
}

QComboBox QAbstractItemView {
    background-color: #1A191E;
    color: #E6E4E0;
    border: 1px solid #3D3A45;
    selection-background-color: #4A3F2E;
    selection-color: #FFF8EC;
    outline: none;
    padding: 4px;
}

/* Lists */
QListWidget {
    border: 1px solid #2E2C34;
    border-radius: 10px;
    background-color: #101012;
    color: #DDDAD4;
    padding: 6px;
    outline: none;
}

QListWidget::item {
    padding: 10px 12px;
    border-radius: 8px;
    margin: 2px 0;
}

QListWidget::item:hover {
    background-color: #1E1D24;
}

QListWidget::item:selected {
    background-color: #2A2520;
    color: #F5EEDF;
    border-left: 3px solid #C9A962;
    padding-left: 9px;
}

/* Log */
QPlainTextEdit#activityLog {
    font-family: "Cascadia Mono", "Consolas", "SF Mono", monospace;
    font-size: 11px;
    background-color: #0A0A0C;
    color: #B8B5AE;
    border: 1px solid #2A2830;
    border-radius: 10px;
    padding: 12px 14px;
    selection-background-color: #4A3F2E;
    selection-color: #FFF8EC;
}

/* Buttons */
QPushButton#primaryButton {
    min-height: 42px;
    padding: 0 28px;
    font-weight: 600;
    font-size: 13px;
    letter-spacing: 0.4px;
    color: #16130C;
    background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
        stop:0 #E8D5A8, stop:0.5 #C9A962, stop:1 #A68940);
    border: 1px solid #E4CF94;
    border-radius: 10px;
}

QPushButton#primaryButton:hover {
    background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
        stop:0 #F0E0B8, stop:0.5 #D4B872, stop:1 #B8944A);
    border-color: #F2E2B8;
}

QPushButton#primaryButton:pressed {
    background: #9A7B38;
    color: #1A1308;
}

QPushButton#primaryButton:disabled {
    color: #5C5954;
    background: #242328;
    border: 1px solid #2E2C32;
}

QPushButton#secondaryButton {
    min-height: 42px;
    padding: 0 22px;
    font-weight: 600;
    font-size: 12px;
    letter-spacing: 0.35px;
    color: #D4C4A8;
    background-color: transparent;
    border: 1px solid #4A4338;
    border-radius: 10px;
}

QPushButton#secondaryButton:hover {
    color: #F0E6D2;
    background-color: #1A1814;
    border-color: #C9A962;
}

QPushButton#secondaryButton:pressed {
    background-color: #252018;
}

QPushButton#secondaryButton:disabled {
    color: #555350;
    border-color: #2E2C30;
}

/* Scrollbars (log + lists) */
QScrollBar:vertical {
    background: #0E0E10;
    width: 10px;
    margin: 4px 2px 4px 0;
    border-radius: 5px;
}

QScrollBar::handle:vertical {
    background: #3D3830;
    min-height: 40px;
    border-radius: 5px;
}

QScrollBar::handle:vertical:hover {
    background: #5C5348;
}

QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical {
    height: 0;
}

QScrollBar:horizontal {
    background: #0E0E10;
    height: 10px;
    margin: 0 4px 2px 4px;
    border-radius: 5px;
}

QScrollBar::handle:horizontal {
    background: #3D3830;
    min-width: 40px;
    border-radius: 5px;
}

QScrollBar::add-line:horizontal, QScrollBar::sub-line:horizontal {
    width: 0;
}
"""


def _apply_dark_palette(app: QApplication) -> None:
    pal = QPalette()
    base = QColor("#0C0C0E")
    alt = QColor("#141418")
    text = QColor("#E6E4E0")
    disabled = QColor("#6B6862")
    pal.setColor(QPalette.ColorRole.Window, base)
    pal.setColor(QPalette.ColorRole.WindowText, text)
    pal.setColor(QPalette.ColorRole.Base, QColor("#101012"))
    pal.setColor(QPalette.ColorRole.AlternateBase, alt)
    pal.setColor(QPalette.ColorRole.Text, text)
    pal.setColor(QPalette.ColorRole.Button, QColor("#1A191E"))
    pal.setColor(QPalette.ColorRole.ButtonText, text)
    pal.setColor(QPalette.ColorRole.Highlight, QColor("#4A3F2E"))
    pal.setColor(QPalette.ColorRole.HighlightedText, QColor("#FFF8EC"))
    pal.setColor(QPalette.ColorRole.PlaceholderText, disabled)
    pal.setColor(QPalette.ColorRole.ToolTipBase, QColor("#1E1D22"))
    pal.setColor(QPalette.ColorRole.ToolTipText, text)
    app.setPalette(pal)
    app.setStyle("Fusion")


class FetchYearsWorker(QThread):
    years_ready = pyqtSignal(list)
    failed = pyqtSignal(str)

    def run(self) -> None:
        try:
            load_dotenv(PROJECT_ROOT / ".env")
            auth = (os.environ.get("B2B_API_AUTH") or os.environ.get("B2B_API_AUTH_COOKIE") or "").strip()
            if not auth:
                self.failed.emit("Missing B2B_API_AUTH in .env (project folder).")
                return
            build_no = os.environ.get("TRANSIT_X_BUILDNUMBER") or os.environ.get("X_BUILDNUMBER") or ""
            session = build_session(auth, build_no)
            years = fetch_catalog_years(session)
            self.years_ready.emit(years)
        except Exception as e:
            self.failed.emit(str(e))


class ScrapeWorker(QThread):
    progress = pyqtSignal(str)
    finished_ok = pyqtSignal()
    failed = pyqtSignal(str)

    def __init__(self, year: str) -> None:
        super().__init__()
        self.year = year

    def run(self) -> None:
        try:
            load_dotenv(PROJECT_ROOT / ".env")
            auth = (os.environ.get("B2B_API_AUTH") or os.environ.get("B2B_API_AUTH_COOKIE") or "").strip()
            if not auth:
                self.failed.emit("Missing B2B_API_AUTH in .env.")
                return
            build_no = os.environ.get("TRANSIT_X_BUILDNUMBER") or os.environ.get("X_BUILDNUMBER") or ""
            session = build_session(auth, build_no)
            writer = CatalogCsvWriter(RESULT_CSV)
            scraper = TransitScraper(
                session,
                out_root=OUTPUT_DIR,
                year_filter=self.year,
                progress_cb=self.progress.emit,
            )
            scraper.load_session_context()
            scraper.run_crawl(writer=writer)
            self.finished_ok.emit()
        except Exception as e:
            self.failed.emit(str(e))


class MainWindow(QMainWindow):
    def __init__(self) -> None:
        super().__init__()
        self.setWindowTitle("Transit · Catalog")
        self._api_years: list[str] = []
        self._fetch_worker: FetchYearsWorker | None = None
        self._scrape_worker: ScrapeWorker | None = None

        root = QWidget()
        root.setObjectName("rootSurface")
        self.setCentralWidget(root)
        outer = QVBoxLayout(root)
        outer.setContentsMargins(28, 24, 28, 24)
        outer.setSpacing(0)

        hero = QFrame()
        hero.setObjectName("heroFrame")
        hero_l = QVBoxLayout(hero)
        hero_l.setContentsMargins(0, 0, 0, 16)
        title = QLabel("Catalog Scraper")
        title.setObjectName("appTitle")
        sub = QLabel("Transit Inc. · B2B inventory · append-only export")
        sub.setObjectName("appSubtitle")
        hero_l.addWidget(title)
        hero_l.addWidget(sub)
        outer.addWidget(hero)

        hint = QLabel(
            "Choose a catalog year. Rows already in output\\result.csv are skipped automatically "
            "(resume after restart). Activity is mirrored to output\\log.txt."
        )
        hint.setObjectName("sectionHint")
        hint.setWordWrap(True)
        outer.addWidget(hint)

        lbl_year = QLabel("Year to scrape")
        lbl_year.setObjectName("fieldLabel")
        outer.addWidget(lbl_year)

        self.year_combo = QComboBox()
        self.year_combo.setMinimumWidth(280)
        self.year_combo.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)
        outer.addWidget(self.year_combo)

        lists_row = QHBoxLayout()
        lists_row.setSpacing(18)
        lists_row.setContentsMargins(0, 8, 0, 0)
        self.list_unscraped = QListWidget()
        self.list_scraped = QListWidget()
        self.list_unscraped.setMinimumHeight(240)
        self.list_scraped.setMinimumHeight(240)
        self.list_unscraped.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Expanding)
        self.list_scraped.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Expanding)
        lists_row.addWidget(self._grouped("No rows yet", self.list_unscraped), 1)
        lists_row.addWidget(self._grouped("Has rows (can resume)", self.list_scraped), 1)
        outer.addLayout(lists_row, 1)

        lbl_log = QLabel("Activity")
        lbl_log.setObjectName("fieldLabel")
        outer.addWidget(lbl_log)

        self.log = QPlainTextEdit()
        self.log.setObjectName("activityLog")
        self.log.setReadOnly(True)
        self.log.setMaximumBlockCount(8000)
        self.log.setMinimumHeight(200)
        self.log.setPlaceholderText("Session log will appear here…")
        outer.addWidget(self.log)

        btn_row = QHBoxLayout()
        btn_row.setSpacing(12)
        btn_row.setContentsMargins(0, 20, 0, 0)
        btn_row.addStretch(1)
        self.btn_refresh = QPushButton("Refresh years")
        self.btn_refresh.setObjectName("secondaryButton")
        self.btn_start = QPushButton("Start scraping")
        self.btn_start.setObjectName("primaryButton")
        self.btn_start.setEnabled(False)
        self.btn_start.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_refresh.setCursor(Qt.CursorShape.PointingHandCursor)
        btn_row.addWidget(self.btn_refresh)
        btn_row.addWidget(self.btn_start)
        outer.addLayout(btn_row)

        self.btn_refresh.clicked.connect(self.start_fetch_years)
        self.btn_start.clicked.connect(self.start_scrape)
        self.year_combo.currentTextChanged.connect(self._update_start_enabled)
        self.year_combo.currentIndexChanged.connect(self._update_start_enabled)

        self._refresh_year_lists()
        QTimer.singleShot(150, self.start_fetch_years)

    def _append_log(self, text: str) -> None:
        """Append to the on-screen log and to output/log.txt (timestamped)."""
        self.log.appendPlainText(text)
        try:
            ensure_dir(OUTPUT_DIR)
            ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            with open(LOG_FILE, "a", encoding="utf-8") as f:
                f.write(f"[{ts}] {text}\n")
        except OSError:
            pass

    def _selected_year(self) -> str:
        data = self.year_combo.currentData()
        if data is not None and str(data).strip():
            return str(data).strip()
        t = self.year_combo.currentText().strip()
        if not t:
            return ""
        return t.split()[0]

    def _grouped(self, title: str, inner: QWidget) -> QGroupBox:
        box = QGroupBox(title)
        v = QVBoxLayout(box)
        v.setContentsMargins(4, 8, 4, 4)
        v.addWidget(inner)
        return box

    def _refresh_year_lists(self) -> None:
        counts = count_rows_by_year(RESULT_CSV)

        self.list_scraped.clear()
        self.list_unscraped.clear()
        self.year_combo.blockSignals(True)
        self.year_combo.clear()

        for y in sorted(self._api_years, reverse=True):
            n = counts.get(y, 0)
            if n > 0:
                self.list_scraped.addItem(f"{y}  ({n:,} rows)")
            else:
                self.list_unscraped.addItem(y)

            label = f"{y}  ({n:,} rows)" if n else y
            self.year_combo.addItem(label, y)

        self.year_combo.blockSignals(False)
        self._update_start_enabled()

    def _update_start_enabled(self) -> None:
        y = self._selected_year()
        busy = self._scrape_worker is not None and self._scrape_worker.isRunning()
        self.btn_start.setEnabled(bool(y) and not busy)

    def start_fetch_years(self) -> None:
        self._append_log("Loading years from API…")
        self.btn_refresh.setEnabled(False)
        self._fetch_worker = FetchYearsWorker()
        self._fetch_worker.years_ready.connect(self._on_years_ready)
        self._fetch_worker.failed.connect(self._on_years_failed)
        self._fetch_worker.finished.connect(lambda: self.btn_refresh.setEnabled(True))
        self._fetch_worker.start()

    def _on_years_ready(self, years: list) -> None:
        self._api_years = list(years)
        self._refresh_year_lists()
        self._append_log(f"Loaded {len(years)} years from API.")

    def _on_years_failed(self, msg: str) -> None:
        self._append_log(f"Error loading years: {msg}")
        QMessageBox.warning(self, "Could not load years", msg)

    def start_scrape(self) -> None:
        year = self._selected_year()
        if not year:
            return
        n_existing = count_rows_by_year(RESULT_CSV).get(year, 0)
        self.btn_start.setEnabled(False)
        self.btn_refresh.setEnabled(False)
        self.year_combo.setEnabled(False)
        if n_existing:
            self._append_log(
                f"--- Starting scrape for year {year} → {RESULT_CSV} "
                f"(resume: {n_existing:,} row(s) already in CSV; duplicates will be skipped) ---"
            )
        else:
            self._append_log(f"--- Starting scrape for year {year} → {RESULT_CSV} ---")
        self._scrape_worker = ScrapeWorker(year)
        self._scrape_worker.progress.connect(self._append_log)
        self._scrape_worker.finished_ok.connect(self._on_scrape_finished)
        self._scrape_worker.failed.connect(self._on_scrape_failed)
        self._scrape_worker.finished.connect(self._on_scrape_thread_finished)
        self._scrape_worker.start()

    def _on_scrape_finished(self) -> None:
        self._append_log("--- Scrape finished ---")
        self._refresh_year_lists()
        QMessageBox.information(
            self,
            "Done",
            f"Data appended to:\n{RESULT_CSV}\n\nLog file:\n{LOG_FILE}",
        )

    def _on_scrape_failed(self, msg: str) -> None:
        self._append_log(f"FAILED: {msg}")
        QMessageBox.critical(self, "Scrape failed", msg)

    def _on_scrape_thread_finished(self) -> None:
        self.btn_refresh.setEnabled(True)
        self.year_combo.setEnabled(True)
        self._update_start_enabled()


def main() -> None:
    app = QApplication(sys.argv)
    app.setApplicationName("Transit Catalog")
    _apply_dark_palette(app)
    app.setStyleSheet(LUXURY_STYLESHEET)

    win = MainWindow()
    win.resize(840, 720)
    win.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
