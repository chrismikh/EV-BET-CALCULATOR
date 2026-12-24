"""Settings, workbook tools and deliberate spelling choices."""
from pathlib import Path

from PyQt6.QtCore import Qt
from PyQt6.QtWidgets import (
    QDialog, QVBoxLayout, QHBoxLayout, QLabel, QPushButton, QScrollArea,
    QMessageBox, QProgressBar, QFrame, QFileDialog, QTabWidget, QWidget,
    QComboBox, QDialogButtonBox, QGridLayout, QLineEdit,
)

try:
    from src.workers import MigrationWorker
    from src.data_processing import load_bet_snapshot
    from src.result_settings import ResultSettings, PROVIDER_ENV_VARS
    from src.preferences import Preferences, OPTIONS
    from src.workbook import preview_workbook, write_workbook
    from src.import_review import ImportReview
except ModuleNotFoundError:
    from workers import MigrationWorker
    from data_processing import load_bet_snapshot
    from result_settings import ResultSettings, PROVIDER_ENV_VARS
    from preferences import Preferences, OPTIONS
    from workbook import preview_workbook, write_workbook
    from import_review import ImportReview


def label(text="", role="Muted"):
    widget = QLabel(text)
    widget.setTextFormat(Qt.TextFormat.PlainText)
    widget.setObjectName(role)
    widget.setWordWrap(True)
    return widget


def action(text, callback, role=""):
    button = QPushButton(text)
    button.setAutoDefault(False)
    button.setObjectName(role)
    button.clicked.connect(callback)
    return button


def card(layout, danger=False):
    section = QFrame()
    section.setObjectName("OddsCard")
    if danger:
        section.setObjectName("DangerZone")
    box = QVBoxLayout(section)
    box.setContentsMargins(15, 13, 15, 13)
    box.setSpacing(9)
    layout.addWidget(section)
    return box


def review_bet_names(parent, reviews):
    if not reviews:
        return {}
    dialog = QDialog(parent)
    dialog.setWindowTitle("Check spellings")
    dialog.resize(720, 210 + 65 * len(reviews))
    layout = QVBoxLayout(dialog)
    layout.setContentsMargins(20, 18, 20, 18)
    layout.setSpacing(10)
    layout.addWidget(label("Check unfamiliar names", "PageTitle"))
    layout.addWidget(label("Choose a saved spelling or keep the new name. Your bet will use the selected spelling."))
    grid = QGridLayout()
    grid.setHorizontalSpacing(14)
    grid.setVerticalSpacing(12)
    grid.setColumnStretch(0, 4)
    grid.setColumnStretch(1, 5)
    grid.addWidget(label("You entered", "PriceTitle"), 0, 0)
    grid.addWidget(label("Save as", "PriceTitle"), 0, 1)
    choices = {}
    for i, (field, (name, entered, suggestions)) in enumerate(reviews.items(), 1):
        left = QVBoxLayout()
        left.addWidget(label(name))
        left.addWidget(label(entered, "PriceTitle"))
        grid.addLayout(left, i, 0)
        choice = QComboBox()
        choice.setAccessibleName(name + " spelling")
        choice.setSizeAdjustPolicy(QComboBox.SizeAdjustPolicy.AdjustToMinimumContentsLengthWithIcon)
        choice.addItem("Select a spelling")
        for suggestion in suggestions:
            choice.addItem("Use " + suggestion, suggestion)
        choice.addItem(f"Keep {entered} (new name)", entered)
        right = QVBoxLayout()
        if suggestions:
            right.addWidget(label("Suggested  ·  " + " / ".join(suggestions)))
        right.addWidget(choice)
        grid.addLayout(right, i, 1)
        choices[field] = choice
    layout.addLayout(grid)
    layout.addStretch()
    buttons = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
    confirm = buttons.button(QDialogButtonBox.StandardButton.Ok)
    confirm.setText("Confirm spellings")
    confirm.setObjectName("PrimaryAction")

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


PROVIDERS = {
    "cito": ("Cito", "CS2, Valorant, Dota 2, LoL, CoD, tennis, MMA"),
    "api_sports": ("API-Sports", "Football, hockey, basketball"),
    "oddspapi": ("OddsPapi", "Football, Dota 2, CS2, LoL, R6S"),
}


class SettingsDialog(QDialog):
    def __init__(self, parent):
        super().__init__(parent)
        self.main_window = parent
        self.setWindowTitle("Settings")
        self.setObjectName("Settings")
        self.resize(820, min(675, self.screen().availableGeometry().height() - 70))
        self.setMinimumSize(720, 450)
        self._selected_file = None
        self._working = False
        self.prefs = getattr(parent, "preferences", Preferences())
        self.result_settings = getattr(parent, "result_settings", None) or ResultSettings()
        root = QVBoxLayout(self)
        root.setContentsMargins(18, 14, 18, 12)
        root.setSpacing(10)
        root.addWidget(label("Settings", "PageTitle"))
        self.tabs = QTabWidget()
        root.addWidget(self.tabs, 1)
        self._general()
        self._tracking()
        self._transfer()
        self._management()
        footer = QHBoxLayout()
        self.footer_note = label()
        footer.addWidget(self.footer_note, 1)
        self.close_button = action("Close", self.accept)
        footer.addWidget(self.close_button)
        root.addLayout(footer)
        self.tabs.currentChanged.connect(self._footer)
        self._footer()

    def _footer(self):
        self.footer_note.setText((
            "General preferences are saved on this device.",
            "Intervals save automatically. Use Save API keys to keep edited keys.",
            "Only confirmed imports change your database.",
            "Exports contain bet data. API keys stay on this device.",
        )[self.tabs.currentIndex()])

    def _tab(self, title):
        area = QScrollArea()
        area.setWidgetResizable(True)
        area.setFrameShape(QFrame.Shape.NoFrame)
        body = QWidget()
        layout = QVBoxLayout(body)
        layout.setContentsMargins(14, 14, 14, 14)
        layout.setSpacing(12)
        area.setWidget(body)
        self.tabs.addTab(area, title)
        return layout

    def _set_pref(self, key, value):
        if self.prefs[key] == value:
            return
        if hasattr(self.main_window, "apply_preferences"):
            self.main_window.apply_preferences(**{key: value})
        else:
            self.prefs.update(**{key: value})

    def _choice(self, key, name):
        combo = QComboBox()
        combo.setAccessibleName(name)
        for option in OPTIONS[key]:
            text = str(option)
            if isinstance(option, int):
                text += " min"
            combo.addItem(text, option)
        combo.setCurrentIndex(combo.findData(self.prefs[key]))
        combo.currentIndexChanged.connect(lambda: self._set_pref(key, combo.currentData()))
        return combo

    def _default_name(self, key, source):
        combo = QComboBox()
        combo.setEditable(True)
        combo.setInsertPolicy(QComboBox.InsertPolicy.NoInsert)
        combo.setAccessibleName("Default " + key)
        combo.setSizeAdjustPolicy(QComboBox.SizeAdjustPolicy.AdjustToMinimumContentsLengthWithIcon)
        combo.addItem("")
        if source is not None:
            combo.addItems([source.itemText(i) for i in range(source.count())])
        combo.lineEdit().setPlaceholderText("Use last saved " + key)
        combo.lineEdit().setClearButtonEnabled(True)
        combo.setCurrentText(self.prefs[key])
        combo.lineEdit().editingFinished.connect(lambda: self._set_pref(key, combo.currentText().strip()))
        combo.activated.connect(lambda: self._set_pref(key, combo.currentText().strip()))
        return combo

    def _general(self):
        layout = self._tab("General")
        self.theme = self._choice("theme", "Theme")
        self.startup = self._choice("startup", "Startup page")
        self.density = self._choice("density", "Table density")
        self.sport = self._default_name("sport", getattr(self.main_window, "form_sport", None))
        self.bookmaker = self._default_name("bookmaker", getattr(self.main_window, "form_provider", None))
        self.timing = self._choice("timing", "Bet timing")
        for title, controls, note in (
            ("Workspace", (("Theme", self.theme), ("Open on startup", self.startup), ("Table density", self.density)),
             "System follows your Windows theme. Compact fits more rows in tables."),
            ("New bet defaults", (("Sport", self.sport), ("Bookmaker", self.bookmaker), ("Bet timing", self.timing)),
             "Leave sport or bookmaker blank to reuse the last saved value. Changes preserve unfinished bets."),
        ):
            box = card(layout)
            box.addWidget(label(title, "PriceTitle"))
            grid = QGridLayout()
            for i, (name, field) in enumerate(controls):
                grid.addWidget(label(name), 0, i)
                grid.addWidget(field, 1, i)
                grid.setColumnStretch(i, 1)
            box.addLayout(grid)
            box.addWidget(label(note))
        layout.addStretch()

    def _tracking(self):
        layout = self._tab("Result Tracking")
        layout.addWidget(label("Link a match to check its result. One supported API key is enough. "
                               "Manual entry and settlement work without keys. Tests use a provider request."))
        self.result_api_edits = {}
        self.result_api_statuses = {}
        self.test_buttons = {}
        self.usage = {}
        grid = QGridLayout()
        grid.setHorizontalSpacing(10)
        grid.setVerticalSpacing(4)
        grid.setColumnStretch(1, 1)
        for i, (provider, (name, sports)) in enumerate(PROVIDERS.items()):
            row = i * 3
            editor = QLineEdit()
            editor.setEchoMode(QLineEdit.EchoMode.Password)
            editor.setMaxLength(4096)
            editor.setPlaceholderText("Enter key or set " + PROVIDER_ENV_VARS[provider])
            editor.setObjectName("result_api_key_" + provider)
            editor.setAccessibleName(name + " API key")
            self.result_api_edits[provider] = editor
            grid.addWidget(label(name, "PriceTitle"), row, 0)
            grid.addWidget(editor, row, 1)
            button = action("Test connection", lambda _, p=provider: self._test(p))
            grid.addWidget(button, row, 2)
            self.test_buttons[provider] = button
            self.usage[provider] = label()
            grid.addWidget(self.usage[provider], row + 1, 0, 2, 1)
            grid.addWidget(label(sports), row + 1, 1, 1, 2)
            status = label()
            self.result_api_statuses[provider] = status
            grid.addWidget(status, row + 2, 1, 1, 2)
            editor.textChanged.connect(lambda _, p=provider: self._api_status(p))
        layout.addLayout(grid)
        keys = QHBoxLayout()
        self.btn_save_result_keys = action("Save API keys", self._save_result_keys, "PrimaryAction")
        self.btn_clear_result_keys = action("Clear saved keys", self._clear_result_keys)
        keys.addWidget(self.btn_save_result_keys)
        keys.addWidget(self.btn_clear_result_keys)
        self.lbl_result_storage_status = label()
        keys.addWidget(self.lbl_result_storage_status, 1)
        layout.addLayout(keys)
        self._refresh_result_api_fields()
        box = card(layout)
        box.addWidget(label("Automatic checks", "PriceTitle"))
        intervals = QHBoxLayout()
        self.normal_minutes = self._choice("normal_minutes", "Standard checks")
        self.fast_minutes = self._choice("fast_minutes", "Live round checks")
        for text, widget in (("Standard", self.normal_minutes), ("Fast markets", self.fast_minutes)):
            intervals.addWidget(label(text, ""))
            intervals.addWidget(widget, 1)
        box.addLayout(intervals)
        box.addWidget(label("Turn on Auto-check in Pending Bets. Fast markets use the shorter interval when pending. "
                            "Counts show requests this session, including tests. Provider limits still apply."))
        layout.addStretch()

    def _api_status(self, provider):
        editor = self.result_api_edits[provider]
        saved = self.result_settings.stored_keys().get(provider, "")
        value = editor.text().strip()
        if saved != value:
            message = "Unsaved key"
            if not value:
                message = "Save to remove this key"
        elif saved:
            message = "Configured locally · not tested"
        elif provider in self.result_settings.keys():
            message = "Configured via environment variable · not tested"
        else:
            message = "Not configured"
        self.result_api_statuses[provider].setText(message)
        self.test_buttons[provider].setEnabled(bool(value or (not saved and provider in self.result_settings.keys())))

    def _counts(self):
        tracker = getattr(self.main_window, "result_tracker", None)
        counts = {}
        if hasattr(tracker, "request_counts"):
            counts = tracker.request_counts()
        for provider, widget in self.usage.items():
            widget.setText(f"{counts.get(provider, 0)} requests")

    def _test(self, provider):
        if self._working or self.main_window._busy:
            return
        keys = self.result_settings.keys()
        value = self.result_api_edits[provider].text().strip()
        if value:
            keys[provider] = value
        self._set_working(True)
        self.result_api_statuses[provider].setText("Testing…")
        def done(message):
            self._set_working(False)
            self.result_api_statuses[provider].setText(message)
            self._counts()
        self.main_window._start_task(lambda: self.main_window.result_tracker.test_connection(keys, provider),
                                     done, lambda _: done("Connection failed. Check your key or try again."))

    def _refresh_result_api_fields(self):
        stored = self.result_settings.stored_keys()
        for provider, editor in self.result_api_edits.items():
            editor.setText(stored.get(provider, ""))
            self._api_status(provider)
        self.lbl_result_storage_status.setText(self.result_settings.storage_message)
        self._counts()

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

    def _transfer(self):
        layout = self._tab("Import && Export")
        box = card(layout)
        first = QHBoxLayout()
        first.addWidget(label("Import from Excel", "PriceTitle"), 1)
        first.addWidget(action("Save template", lambda: self._export(template=True)))
        box.addLayout(first)
        box.addWidget(label("1. Choose a workbook with a MATCHBET sheet. Only columns A–J are imported. "
                            "Leave Result blank for pending bets."))
        self.drop_frame = QFrame()
        self.drop_frame.setObjectName("DropArea")
        self.drop_frame.setAcceptDrops(True)
        self.drop_frame.dragEnterEvent = self._drag_enter
        self.drop_frame.dropEvent = self._drop_event
        drop = QHBoxLayout(self.drop_frame)
        self.lbl_selected_file = label("Drop an .xlsx file here", "")
        drop.addWidget(self.lbl_selected_file, 1)
        self.btn_browse = action("Browse files", self._browse_file)
        drop.addWidget(self.btn_browse)
        box.addWidget(self.drop_frame)
        row = QHBoxLayout()
        row.addWidget(label("2. Preview bets, check duplicates and confirm the import."), 1)
        self.btn_migrate = action("Preview import", self._start_migration, "PrimaryAction")
        self.btn_migrate.setEnabled(False)
        row.addWidget(self.btn_migrate)
        box.addLayout(row)
        self.migration_progress = QProgressBar()
        self.migration_progress.hide()
        box.addWidget(self.migration_progress)
        self.lbl_migration_status = label()
        box.addWidget(self.lbl_migration_status)
        box = card(layout)
        box.addWidget(label("Export all bets", "PriceTitle"))
        box.addWidget(label("Save pending and settled bets to Excel. Dates, IDs and tracking details are included "
                            "for reference. Importing the sheet creates new records without these extra fields."))
        box.addWidget(action("Export database", self._export), 0, Qt.AlignmentFlag.AlignLeft)
        layout.addStretch()

    def _management(self):
        layout = self._tab("Data Management")
        box = card(layout)
        box.addWidget(label("Your database", "PriceTitle"))
        self.database_summary = label()
        box.addWidget(self.database_summary)
        self._summary()
        box.addWidget(action("Export all bets to Excel", self._export), 0, Qt.AlignmentFlag.AlignLeft)
        danger = card(layout, danger=True)
        danger.addWidget(label("Delete all bets", "PriceTitle"))
        danger.addWidget(label("Permanently remove every pending and settled bet from the connected database "
                               "on all devices. This cannot be undone. Export a copy first to keep a record."))
        danger.addWidget(label("Type DELETE to enable the final confirmation.", ""))
        row = QHBoxLayout()
        self.delete_phrase = QLineEdit()
        self.delete_phrase.setPlaceholderText("DELETE")
        self.delete_phrase.setAccessibleName("Type DELETE to confirm deletion")
        row.addWidget(self.delete_phrase, 1)
        self.btn_reset_db = action("Delete all bets…", self._reset_database, "Destructive")
        self.btn_reset_db.setEnabled(False)
        self.delete_phrase.textChanged.connect(lambda text: self.btn_reset_db.setEnabled(
            text == "DELETE" and bool(self.main_window.all_bets)))
        row.addWidget(self.btn_reset_db)
        danger.addLayout(row)
        self.lbl_reset_status = label()
        danger.addWidget(self.lbl_reset_status)
        layout.addStretch()

    def _summary(self):
        rows = getattr(self.main_window, "all_bets", [])
        settled = sum(bool(row[8]) for row in rows)
        self.database_summary.setText(f"{len(rows):,} loaded   ·   {len(rows) - settled:,} pending   ·   {settled:,} settled")

    def _export(self, *, template=False):
        if self._working or self.main_window._busy:
            return
        title, name = "Export all bets", "all-bets.xlsx"
        if template:
            title, name = "Save Excel template", "bet-template.xlsx"
        path, _ = QFileDialog.getSaveFileName(self, title, name, "Excel workbook (*.xlsx)")
        if not path:
            return
        if not path.lower().endswith(".xlsx"):
            path += ".xlsx"
            if Path(path).exists():
                QMessageBox.warning(self, title, "File already exists. Choose the exact filename to replace it.")
                return
        self._set_working(True)
        self.footer_note.setText("Preparing workbook…")
        def operation():
            snapshot = None
            if not template:
                snapshot = self.main_window.db.fetch_bet_snapshot_records(force_refresh=True)
            write_workbook(path, snapshot)
            if template:
                return "Saved template"
            return f"Exported {len(snapshot[0]):,} bets"
        def done(message):
            self._set_working(False)
            self.footer_note.setText(message + " · " + Path(path).name)
        def failed(message):
            self._set_working(False)
            self._footer()
            QMessageBox.warning(self, title, message)
        self.main_window._start_task(operation, done, failed)

    def _set_working(self, working):
        self._working = working
        self.tabs.setEnabled(not working)
        self.close_button.setEnabled(not working)
        self.drop_frame.setAcceptDrops(not working)

    def done(self, result):
        if self._working:
            return
        stored = self.result_settings.stored_keys()
        if any(edit.text().strip() != stored.get(provider, "") for provider, edit in self.result_api_edits.items()):
            answer = QMessageBox.question(self, "Unsaved API keys", "Discard your unsaved API key changes?",
                                          QMessageBox.StandardButton.Discard | QMessageBox.StandardButton.Cancel,
                                          QMessageBox.StandardButton.Cancel)
            if answer != QMessageBox.StandardButton.Discard:
                return
        for key in ("sport", "bookmaker"):
            self._set_pref(key, getattr(self, key).currentText().strip())
        super().done(result)

    def _browse_file(self):
        path, _ = QFileDialog.getOpenFileName(self, "Select workbook", "", "Excel workbook (*.xlsx)")
        if path:
            self._set_selected_file(path)

    def _set_selected_file(self, path):
        self._selected_file = path
        self.lbl_selected_file.setText(Path(path).name)
        self.lbl_selected_file.setToolTip(path)
        self.btn_migrate.setEnabled(True)
        self.migration_progress.hide()
        self.lbl_migration_status.clear()

    def _drag_enter(self, event):
        if any(url.toLocalFile().lower().endswith(".xlsx") for url in event.mimeData().urls()):
            event.acceptProposedAction()

    def _drop_event(self, event):
        for url in event.mimeData().urls():
            path = url.toLocalFile()
            if path.lower().endswith(".xlsx"):
                self._set_selected_file(path)
                event.acceptProposedAction()
                break

    def _start_migration(self):
        if self._working or self.main_window._busy or not self._selected_file:
            return
        path = self._selected_file
        self._set_working(True)
        self.migration_progress.hide()
        self.lbl_migration_status.setText("Checking workbook and saved bets…")
        def preview():
            existing = self.main_window.db.fetch_all_bets(force_refresh=True)
            return preview_workbook(path, existing)
        def failed(message):
            self._set_working(False)
            self.lbl_migration_status.setText("Could not preview. " + message)
        def loaded(rows):
            self._set_working(False)
            if not rows:
                self.lbl_migration_status.setText("No bets found. Add rows below the MATCHBET headers.")
                return
            dialog = ImportReview(self, rows)
            confirmed = dialog.exec() == QDialog.DialogCode.Accepted
            records = dialog.records
            dialog.deleteLater()
            if not confirmed or not records:
                self.lbl_migration_status.setText(f"Reviewed {len(rows)} rows. No changes made.")
                return
            self.skipped = len(rows) - len(records)
            self._set_working(True)
            self.migration_progress.setValue(0)
            self.migration_progress.show()
            self.lbl_migration_status.setText("Importing confirmed bets…")
            worker = MigrationWorker(path, self.main_window.db, reviewed=records)
            worker.progress.connect(self._on_migration_progress)
            self.main_window._run_worker(worker, self._on_migration_finished)
        self.main_window._start_task(preview, loaded, failed)

    def _on_migration_progress(self, current, total):
        if total:
            self.migration_progress.setValue(int(current * 100 / total))
        self.lbl_migration_status.setText(f"Processing row {current} of {total}…")

    def _on_migration_finished(self, ok, msg, total, settled, pending):
        if ok:
            self.migration_progress.setValue(100)
            self.lbl_migration_status.setText(
                f"Import complete. {total} confirmed · {settled} settled · {pending} pending · {self.skipped} skipped")
            self.btn_migrate.setEnabled(False)
        else:
            self.lbl_migration_status.setText(f"Import stopped. {msg} · {total} confirmed. You can retry safely.")
        self._reload()

    def _reload(self):
        def loaded(snapshot):
            self.main_window._apply_snapshot(snapshot)
            self.delete_phrase.clear()
            self._summary()
            self._set_working(False)
        def failed(message):
            self._set_working(False)
            self.footer_note.setText("Refresh failed. Close settings and refresh data before continuing.")
        self.main_window._start_task(lambda: load_bet_snapshot(self.main_window.db, True), loaded, failed)

    def _reset_database(self):
        if self._working or self.main_window._busy or self.delete_phrase.text() != "DELETE":
            return
        rows = self.main_window.all_bets
        if not rows:
            return
        self.delete_phrase.clear()
        reply = QMessageBox.warning(
            self, "Permanently delete all bets?",
            f"Delete all {len(rows):,} loaded bets from your connected database? This cannot be undone.",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.Cancel,
            QMessageBox.StandardButton.Cancel)
        if reply != QMessageBox.StandardButton.Yes:
            return
        self._set_working(True)
        self.lbl_reset_status.setText("Deleting bets…")
        expected = (rows, self.main_window.tracking_metadata)
        def deleted(count):
            self.lbl_reset_status.setText(f"Deleted {count} bets.")
            self._reload()
        def failed(message):
            self.lbl_reset_status.setText(message)
            self._reload()
        self.main_window._start_task(lambda: self.main_window.db.delete_all_bets(expected=expected), deleted, failed)
