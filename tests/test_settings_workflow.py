import os
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch

from openpyxl import load_workbook
from PyQt6.QtCore import QSettings
from PyQt6.QtWidgets import QApplication, QDialog, QFileDialog, QMessageBox

from src.data_processing import load_bet_snapshot
from src.database import DatabaseManager
from src.dialogs import SettingsDialog, ImportReview
from src.main_window import MainWindow
from src.preferences import Preferences
from src.result_settings import ResultSettings
from src.workbook import preview_workbook, write_workbook, import_records
from tests.helpers import Auth, MemorySession, bet
from tests.test_ui import wait_until

APP = QApplication.instance() or QApplication([])


class SettingsTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.directory = Path(temp.name)
        self.path = self.directory / "bets.xlsx"
        self.session = MemorySession()
        self.session.docs["one"] = bet()
        self.db = DatabaseManager(Auth(), self.session)
        self.keys = ResultSettings(self.directory / "empty", environ={})
        self.win = MainWindow(self.db, self.keys, preferences=Preferences(self.store()))
        self.win._apply_snapshot(load_bet_snapshot(self.db))
        self.dialog = SettingsDialog(self.win)

    def store(self):
        return QSettings(str(self.directory / "local.ini"), QSettings.Format.IniFormat)

    def wait(self):
        wait_until(lambda: not self.win._jobs and not self.dialog._working, seconds=10)

    def tearDown(self):
        self.wait()
        with patch.object(QMessageBox, "question", return_value=QMessageBox.StandardButton.Discard):
            self.dialog.close()
        self.win.close()
        self.win.deleteLater()
        APP.processEvents()

    def workbook(self, *rows):
        write_workbook(self.path)
        workbook = load_workbook(self.path)
        for row in rows:
            workbook.active.append(row)
        workbook.save(self.path)
        workbook.close()
        self.dialog._set_selected_file(str(self.path))

    def test_preferences_persist_and_keep_a_draft_unchanged(self):
        w, d = self.win, self.dialog
        d.startup.setCurrentText("Statistics")
        d.sport.setCurrentText("Tennis")
        d.sport.lineEdit().editingFinished.emit()
        d.bookmaker.setEditText("Book A")
        d.bookmaker.lineEdit().editingFinished.emit()
        d.timing.setCurrentText("Live")
        self.assertEqual(w.form_live_status.currentData(), "LIVE")
        self.assertEqual(w.form_provider.currentText(), "Book A")
        w.form_sport.setCurrentText("LoL")
        w.form_tournament.setCurrentText("Worlds")
        draft = w._entry_state()
        d.density.setCurrentText("Compact")
        d.theme.setCurrentText("Light")
        d.timing.setCurrentText("Pre-match")
        d.normal_minutes.setCurrentText("120 min")
        d.fast_minutes.setCurrentText("15 min")
        self.assertEqual(w._entry_state(), draft)
        self.assertEqual(w._tracking_timer.interval(), 120 * 60 * 1000)
        self.assertEqual(w.result_tracker.fast_minutes, 15)
        other = MainWindow(DatabaseManager(Auth(), MemorySession()), self.keys, preferences=Preferences(self.store()))
        try:
            self.assertEqual(other.current_view, "statistics")
            self.assertEqual(other.stats_table.verticalHeader().defaultSectionSize(), 28)
            self.assertEqual(other.form_live_status.currentData(), "NOT LIVE")
            self.assertEqual(other.form_sport.currentText(), "Tennis")
            self.assertEqual(other.form_provider.currentText(), "Book A")
            self.assertFalse(other.dark_mode)
        finally:
            other.close()
            other.deleteLater()

    def test_probe_uses_edited_key_without_saving_or_leaking_errors(self):
        d = self.dialog
        d.result_api_edits["cito"].setText("test-only")
        with patch.object(self.win.result_tracker, "test_connection", side_effect=ValueError("test-only")) as test:
            d.test_buttons["cito"].click()
            self.wait()
            test.assert_called_once_with({"cito": "test-only"}, "cito")
        self.assertNotIn("test-only", d.result_api_statuses["cito"].text())
        self.assertFalse(self.keys.stored_keys())
        d.result_api_edits["cito"].clear()

    def test_preview_cancel_confirmation_and_retry(self):
        row = ["CS2", "IEM", "A vs B", "Match: B", "LIVE", 2, 5, "Win", None, "P1"]
        self.workbook(row, row)
        with patch.object(ImportReview, "exec", return_value=QDialog.DialogCode.Rejected):
            self.dialog.btn_migrate.click()
            self.wait()
        self.assertEqual(self.session.commits, 0)
        seen = []

        def accept(review):
            seen.append(len(review.records))
            review.include.setChecked(True)
            seen.append(len(review.records))
            # The worker must write exactly what was reviewed.
            self.path.rename(self.directory / "moved.xlsx")
            return QDialog.DialogCode.Accepted

        with patch.object(ImportReview, "exec", accept):
            self.dialog.btn_migrate.click()
            self.wait()
        self.assertEqual(seen, [1, 2])
        self.assertEqual(len(self.win.all_bets), 3)
        self.assertIn("2 confirmed", self.dialog.lbl_migration_status.text())
        rows = preview_workbook(self.directory / "moved.xlsx", self.win.all_bets)
        self.assertEqual([r.status for r in rows], ["Already imported", "Already imported"])
        self.assertFalse(import_records(rows))

    def test_invalid_rows_block_import(self):
        self.workbook(["CS2", "IEM", "A vs B", "Match: B", "LIVE", 2],
                      ["LoL", "Worlds", "A vs B", "Match: B", "LIVE", "bad"],
                      ["LoL", "Worlds", "A vs B", "Match: A", "LIVE", 2, 5, "not settled"])
        preview = preview_workbook(self.path)
        review = ImportReview(self.dialog, preview)
        self.assertEqual(review.filter.currentText(), "Invalid")
        self.assertEqual(review.model.rowCount(), 2)
        self.assertFalse(review.confirm.isEnabled())
        with self.assertRaisesRegex(ValueError, "Row 3"):
            import_records(preview)
        review.close()
        self.assertEqual(self.session.commits, 0)

    def test_export_preserves_dates_metadata_and_literal_text(self):
        self.session.docs["two"] = bet(result="", profit=0, matchup="=SUM(1,2)")
        self.session.docs["one"]["settlement_note"] = "Example"
        with patch.object(QFileDialog, "getSaveFileName", return_value=(str(self.path), "")):
            self.dialog._export()
            self.wait()
        book = load_workbook(self.path)
        try:
            sheet = book["MATCHBET"]
            self.assertEqual(sheet.max_row, 3)
            self.assertEqual(sheet["C3"].data_type, "s")
            self.assertEqual(sheet["K2"].value, self.session.docs["one"]["date_created"])
            self.assertEqual(sheet["M2"].value, "Example")
        finally:
            book.close()
        self.assertEqual(len(preview_workbook(self.path)), 2)

    def test_delete_phrase_cancel_and_changed_snapshot(self):
        d = self.dialog
        self.assertFalse(d.btn_reset_db.isEnabled())
        d.delete_phrase.setText("DELETE extra")
        self.assertFalse(d.btn_reset_db.isEnabled())
        d.delete_phrase.setText("DELETE")
        with patch.object(QMessageBox, "warning", return_value=QMessageBox.StandardButton.Cancel):
            d.btn_reset_db.click()
        self.assertEqual(self.session.commits, 0)
        self.assertFalse(d.btn_reset_db.isEnabled())
        self.session.docs["two"] = bet(result="", profit=0)
        with patch.object(QMessageBox, "warning", return_value=QMessageBox.StandardButton.Yes):
            d.delete_phrase.setText("DELETE")
            d.btn_reset_db.click()
            self.wait()
            self.assertEqual(self.session.commits, 0)
            self.assertIn("changed", d.lbl_reset_status.text())
            self.assertEqual(len(self.win.all_bets), 2)
            d.delete_phrase.setText("DELETE")
            d.btn_reset_db.click()
            self.wait()
        self.assertEqual(len(self.win.all_bets), 0)
        self.assertFalse(self.session.docs)
