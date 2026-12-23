from __future__ import annotations

import os
from typing import Optional

from PyQt6.QtCore import Qt
from PyQt6.QtGui import QIcon
from PyQt6.QtWidgets import (
    QDialog, QVBoxLayout, QHBoxLayout, QLabel, QPushButton,
    QMessageBox, QProgressBar, QFrame, QFileDialog, QTabWidget, QWidget,
    QComboBox, QDialogButtonBox, QFormLayout, QLineEdit
)

try:
    from src.utils import resource_path
except ModuleNotFoundError:
    from utils import resource_path

try:
    from src.workers import MigrationWorker
    from src.data_processing import load_bet_snapshot
    from src.result_settings import ResultSettings, PROVIDER_ENV_VARS
except ModuleNotFoundError:
    from workers import MigrationWorker
    from data_processing import load_bet_snapshot
    from result_settings import ResultSettings, PROVIDER_ENV_VARS

def review_bet_names(parent, reviews):
    """Require a deliberate spelling choice for every unfamiliar form name."""
    if not reviews:
        return {}

    dialog = QDialog(parent)
    dialog.setWindowTitle("Confirm bet spellings")
    dialog.setMinimumWidth(440)
    layout = QVBoxLayout(dialog)
    instructions = QLabel(
        "These names have not been used in your saved bets. Select an existing "
        "spelling or confirm that the entered name is new."
    )
    instructions.setWordWrap(True)
    layout.addWidget(instructions)

    form = QFormLayout()
    choices = {}
    for field, (label, entered, suggestions) in reviews.items():
        combo = QComboBox()
        combo.addItem("Select a spelling")
        for suggestion in suggestions:
            combo.addItem(f"Use {suggestion}", suggestion)
        combo.addItem(f"Keep {entered} (new name)", entered)
        form.addRow(f"{label} · {entered}", combo)
        choices[field] = combo
    layout.addLayout(form)

    buttons = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
    confirm = buttons.button(QDialogButtonBox.StandardButton.Ok)
    confirm.setText("Confirm")

    def update_confirmation():
        confirm.setEnabled(all(combo.currentData() is not None for combo in choices.values()))

    for combo in choices.values():
        combo.currentIndexChanged.connect(update_confirmation)
    update_confirmation()
    buttons.accepted.connect(dialog.accept)
    buttons.rejected.connect(dialog.reject)
    layout.addWidget(buttons)
    if dialog.exec() != QDialog.DialogCode.Accepted:
        return None
    return {field: combo.currentData() for field, combo in choices.items()}


class SettingsDialog(QDialog):
    """Settings for appearance, result API credentials and database management."""

    def __init__(self, parent: "MainWindow"):
        super().__init__(parent)
        self.main_window = parent
        self.setWindowTitle("Settings")
        self.setFixedSize(650, 560)
        self.setModal(True)
        self._selected_file: Optional[str] = None
        self._working = False
        if not hasattr(self.main_window, "result_settings"):
            self.main_window.result_settings = ResultSettings()
        self.result_settings = self.main_window.result_settings
        self._build_ui()

    def _build_ui(self):
        root = QVBoxLayout(self)
        root.setContentsMargins(12, 12, 12, 12)
        root.setSpacing(10)

        # Tab widget
        self.tabs = QTabWidget()
        root.addWidget(self.tabs, 1)

        # --- Tab 1: Appearance ---
        appearance_tab = QWidget()
        a_layout = QVBoxLayout(appearance_tab)
        a_layout.setContentsMargins(16, 16, 16, 16)
        a_layout.setSpacing(12)

        a_title = QLabel("Theme")
        a_title.setStyleSheet("font-size: 15px; font-weight: bold;")
        a_layout.addWidget(a_title)

        self.lbl_current_theme = QLabel(self._theme_status_text())
        self.lbl_current_theme.setStyleSheet("font-size: 13px;")
        a_layout.addWidget(self.lbl_current_theme)

        self.btn_theme = QPushButton()
        self.btn_theme.setCheckable(True)
        self.btn_theme.setChecked(self.main_window.dark_mode)
        self._sync_theme_button()
        self.btn_theme.toggled.connect(self._on_theme_toggled)
        a_layout.addWidget(self.btn_theme)

        a_layout.addStretch(1)
        self.tabs.addTab(appearance_tab, "Appearance")

        # Result providers have separate credentials from the Firebase database.
        self._build_result_api_tab()

        # --- Tab 2: Data Migration ---
        migration_tab = QWidget()
        m_layout = QVBoxLayout(migration_tab)
        m_layout.setContentsMargins(16, 16, 16, 16)
        m_layout.setSpacing(10)

        m_title = QLabel("Import Data from Excel (.xlsx)")
        m_title.setStyleSheet("font-size: 15px; font-weight: bold;")
        m_layout.addWidget(m_title)

        # Format instructions
        fmt_info = QLabel(
            "\U0001f4cb <b>Google Sheet / Excel Format Requirements:</b><br><br>"
            "Your file must have a sheet named <b>MATCHBET</b> with columns (in order):<br>"
            "&nbsp;&nbsp;A: Sport &nbsp; B: Tournament &nbsp; C: Matchup &nbsp; D: Bet<br>"
            "&nbsp;&nbsp;E: Live Status (LIVE or NOT LIVE) &nbsp; F: Odds<br>"
            "&nbsp;&nbsp;G: Bet Amount &nbsp; H: Result (Win/Lose) &nbsp; I: Profit<br>"
            "&nbsp;&nbsp;J: Provider (optional, defaults to BetBy)<br><br>"
            "\u26a0\ufe0f First row = headers (skipped). Empty Sport rows skipped.<br>"
            "\u26a0\ufe0f Bets without Result are imported as pending."
        )
        fmt_info.setWordWrap(True)
        fmt_info.setStyleSheet("font-size: 12px;")
        m_layout.addWidget(fmt_info)

        # Drag-and-drop area
        self.drop_frame = QFrame()
        self.drop_frame.setFrameShape(QFrame.Shape.StyledPanel)
        self.drop_frame.setMinimumHeight(80)
        self.drop_frame.setStyleSheet(
            "QFrame { border: 2px dashed #6c7086; border-radius: 10px; }"
            "QFrame:hover { border-color: #89b4fa; }"
        )
        self.drop_frame.setAcceptDrops(True)
        self.drop_frame.dragEnterEvent = self._drag_enter
        self.drop_frame.dropEvent = self._drop_event
        drop_layout = QVBoxLayout(self.drop_frame)
        drop_layout.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.lbl_drop = QLabel(
            "Drag and drop your .xlsx file here\nor click Browse below"
        )
        self.lbl_drop.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.lbl_drop.setStyleSheet("border: none; color: #6c7086; font-size: 13px;")
        drop_layout.addWidget(self.lbl_drop)
        m_layout.addWidget(self.drop_frame)

        # Browse button
        self.btn_browse = QPushButton("Browse Files")
        self.btn_browse.clicked.connect(self._browse_file)
        m_layout.addWidget(self.btn_browse)

        # Selected file label
        self.lbl_selected_file = QLabel("No file selected")
        self.lbl_selected_file.setStyleSheet("font-size: 12px;")
        self.lbl_selected_file.setWordWrap(True)
        m_layout.addWidget(self.lbl_selected_file)

        # Start Migration button
        self.btn_migrate = QPushButton("Start Migration")
        self.btn_migrate.setEnabled(False)
        self.btn_migrate.clicked.connect(self._start_migration)
        m_layout.addWidget(self.btn_migrate)

        # Progress bar (hidden initially)
        self.migration_progress = QProgressBar()
        self.migration_progress.setRange(0, 100)
        self.migration_progress.hide()
        m_layout.addWidget(self.migration_progress)

        # Status label
        self.lbl_migration_status = QLabel("")
        self.lbl_migration_status.setWordWrap(True)
        m_layout.addWidget(self.lbl_migration_status)

        m_layout.addStretch(1)
        self.tabs.addTab(migration_tab, "Data Migration")

        # --- Tab 3: Database Reset ---
        reset_tab = QWidget()
        r_layout = QVBoxLayout(reset_tab)
        r_layout.setContentsMargins(16, 16, 16, 16)
        r_layout.setSpacing(12)

        r_title = QLabel("Reset Database")
        r_title.setStyleSheet("font-size: 15px; font-weight: bold;")
        r_layout.addWidget(r_title)

        r_desc = QLabel(
            "This will permanently delete <b>all bets</b> from the database "
            "(both settled and pending). This action cannot be undone."
        )
        r_desc.setWordWrap(True)
        r_desc.setStyleSheet("font-size: 13px;")
        r_layout.addWidget(r_desc)

        self.btn_reset_db = QPushButton("Delete All Data")
        self.btn_reset_db.setStyleSheet(
            "QPushButton { background-color: #e74c3c; color: white; font-weight: bold; }"
            "QPushButton:hover { background-color: #c0392b; }"
        )
        self.btn_reset_db.clicked.connect(self._reset_database)
        r_layout.addWidget(self.btn_reset_db)

        self.lbl_reset_status = QLabel("")
        self.lbl_reset_status.setWordWrap(True)
        r_layout.addWidget(self.lbl_reset_status)

        r_layout.addStretch(1)
        self.tabs.addTab(reset_tab, "Database")

        # --- Close button ---
        btn_close = QPushButton("Close")
        btn_close.clicked.connect(self.accept)
        close_row = QHBoxLayout()
        close_row.addStretch(1)
        close_row.addWidget(btn_close)
        root.addLayout(close_row)

    def _build_result_api_tab(self):
        tab = QWidget()
        layout = QVBoxLayout(tab)
        layout.setContentsMargins(16, 16, 16, 16)
        layout.setSpacing(12)

        title = QLabel("Result API credentials")
        title.setStyleSheet("font-size: 15px; font-weight: bold;")
        layout.addWidget(title)

        details = QLabel(
            "Enter your API keys from the providers below. Adding keys is optional; "
            "you can continue entering and settling bets manually."
        )
        details.setWordWrap(True)
        layout.addWidget(details)

        providers = {
            "cito": "Cito API (500/month)",
            "api_sports": "API-Sports (100/day per API)",
            "oddspapi": "OddsPapi (250/month)",
        }
        self.result_api_edits = {}
        self.result_api_statuses = {}
        form = QFormLayout()
        form.setVerticalSpacing(10)
        for provider, label in providers.items():
            row = QWidget()
            row_layout = QVBoxLayout(row)
            row_layout.setContentsMargins(0, 0, 0, 0)
            row_layout.setSpacing(3)
            key_input = QLineEdit()
            key_input.setEchoMode(QLineEdit.EchoMode.Password)
            key_input.setMaxLength(4096)
            key_input.setPlaceholderText(f"Enter key or set {PROVIDER_ENV_VARS[provider]}")
            key_input.setObjectName(f"result_api_key_{provider}")
            status = QLabel()
            status.setStyleSheet("font-size: 12px;")
            row_layout.addWidget(key_input)
            row_layout.addWidget(status)
            form.addRow(label, row)
            self.result_api_edits[provider] = key_input
            self.result_api_statuses[provider] = status
        layout.addLayout(form)

        self.lbl_result_storage_status = QLabel()
        self.lbl_result_storage_status.setWordWrap(True)
        layout.addWidget(self.lbl_result_storage_status)

        buttons = QHBoxLayout()
        self.btn_save_result_keys = QPushButton("Save API Keys")
        self.btn_save_result_keys.clicked.connect(self._save_result_keys)
        buttons.addWidget(self.btn_save_result_keys)
        self.btn_clear_result_keys = QPushButton("Clear Saved Keys")
        self.btn_clear_result_keys.clicked.connect(self._clear_result_keys)
        buttons.addWidget(self.btn_clear_result_keys)
        buttons.addStretch(1)
        layout.addLayout(buttons)

        guidance = QLabel(
            "Result checks run only while the application is open. If a match result can be "
            "determined, the app proposes a settlement for your review rather than silently "
            "changing the bet. Provider coverage and free request allowances can change. "
            "Keys stay local; they are not included in the Firestore data."
        )
        guidance.setWordWrap(True)
        guidance.setStyleSheet("font-size: 12px;")
        layout.addWidget(guidance)
        layout.addStretch(1)
        self.tabs.addTab(tab, "Result APIs")

        self._refresh_result_api_fields()

    def _refresh_result_api_fields(self):
        stored = self.result_settings.stored_keys()
        effective = self.result_settings.keys()
        for provider, editor in self.result_api_edits.items():
            editor.setText(stored.get(provider, ""))
            if provider in stored:
                status = "Configured locally (not tested)"
            elif provider in effective:
                status = "Configured via environment variable (not tested)"
            else:
                status = "Not configured"
            self.result_api_statuses[provider].setText(status)
        self.lbl_result_storage_status.setText(self.result_settings.storage_message)

    def _save_result_keys(self):
        if self._working:
            return
        try:
            self.result_settings.set_keys({
                provider: edit.text() for provider, edit in self.result_api_edits.items()
            })
        except ValueError:
            self.lbl_result_storage_status.setText("Invalid API configuration. Please review the entered keys.")
            return
        self._refresh_result_api_fields()

    def _clear_result_keys(self):
        if self._working:
            return
        answer = QMessageBox.question(
            self, "Clear API keys",
            "Clear locally configured API keys? Keys supplied through environment variables will still apply.",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No,
        )
        if answer != QMessageBox.StandardButton.Yes:
            return
        self.result_settings.set_keys({})
        self._refresh_result_api_fields()

    # -- helpers --
    def _theme_status_text(self) -> str:
        mode = "Dark Mode" if self.main_window.dark_mode else "Light Mode"
        return f"Current Theme: {mode}"

    def _sync_theme_button(self):
        dark = self.main_window.dark_mode
        self.btn_theme.setText(" Light Mode" if dark else " Dark Mode")
        self.btn_theme.setIcon(
            QIcon(resource_path("icons/moon.svg" if dark else "icons/sun.svg"))
        )
        self.btn_theme.setToolTip("Toggle Dark / Light theme")

    def _on_theme_toggled(self, checked: bool):
        self.main_window.on_theme_toggled(checked)
        self.lbl_current_theme.setText(self._theme_status_text())
        self._sync_theme_button()

    # -- file handling --
    def _browse_file(self):
        path, _ = QFileDialog.getOpenFileName(
            self, "Select Excel File", "", "Excel Files (*.xlsx)"
        )
        if path:
            self._set_selected_file(path)

    def _set_selected_file(self, path: str):
        self._selected_file = path
        name = os.path.basename(path)
        self.lbl_selected_file.setText(f"{name}\n{path}")
        self.btn_migrate.setEnabled(True)

    def _drag_enter(self, event):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()

    def _drop_event(self, event):
        for url in event.mimeData().urls():
            path = url.toLocalFile()
            if path.lower().endswith(".xlsx"):
                self._set_selected_file(path)
                break

    # -- migration --
    def _start_migration(self):
        if self.main_window._busy or self._working:
            return
        if not self._selected_file or not os.path.isfile(self._selected_file):
            QMessageBox.warning(self, "File Error", "Selected file does not exist.")
            return
        self._set_working(True)
        self.migration_progress.setValue(0)
        self.migration_progress.show()
        self.lbl_migration_status.setText("Validating workbook...")
        worker = MigrationWorker(self._selected_file, self.main_window.db)
        worker.progress.connect(self._on_migration_progress)
        self.main_window._run_worker(worker, self._on_migration_finished)

    def _set_working(self, working):
        self._working = working
        self.btn_migrate.setEnabled(not working and bool(self._selected_file))
        self.btn_browse.setEnabled(not working)
        self.btn_reset_db.setEnabled(not working)
        self.drop_frame.setAcceptDrops(not working)
        self.btn_save_result_keys.setEnabled(not working)
        self.btn_clear_result_keys.setEnabled(not working)
        for editor in self.result_api_edits.values():
            editor.setEnabled(not working)

    def done(self, result):
        if not self._working:
            super().done(result)

    def _on_migration_progress(self, current: int, total: int):
        if total > 0:
            self.migration_progress.setValue(int(current / total * 100))
        self.lbl_migration_status.setText(f"Processing row {current} / {total}...")

    def _on_migration_finished(self, ok: bool, msg: str, total: int, settled: int, pending: int):
        self._set_working(False)
        self.migration_progress.setValue(100 if ok else 0)
        if ok:
            self.lbl_migration_status.setText(
                f"Import complete: {total} rows imported or already present ({settled} settled, {pending} pending)."
            )
            self.btn_migrate.setEnabled(False)
        else:
            self.lbl_migration_status.setText(
                f"Import stopped: {msg}\n{total} rows confirmed. You can retry safely."
            )
        # Even failed imports may have completed earlier batches.
        self.main_window.refresh_data(force=True, force_network=True)

    # -- database reset --
    def _reset_database(self):
        reply = QMessageBox.warning(
            self,
            "Confirm Database Reset",
            "Are you sure you want to delete ALL bets from the database?\n\n"
            "This action cannot be undone.",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No,
        )
        if reply != QMessageBox.StandardButton.Yes:
            return
        if self.main_window._busy or self._working:
            return
        self._set_working(True)
        self.lbl_reset_status.setText("Deleting data...")
        def operation():
            count = self.main_window.db.delete_all_bets()
            return count, load_bet_snapshot(self.main_window.db)
        def deleted(result):
            count, snapshot = result
            self._set_working(False)
            self.lbl_reset_status.setText(f"Deleted {count} bet(s). Database is now empty.")
            self.main_window._apply_snapshot(snapshot)
        def failed(info):
            self._set_working(False)
            self.lbl_reset_status.setText(info)
            self.main_window.refresh_data(force=True, force_network=True)
        self.main_window._start_task(operation, deleted, failed)
