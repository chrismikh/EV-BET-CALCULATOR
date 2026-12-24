import os
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import unittest
from unittest.mock import patch

from PyQt6.QtCore import Qt
from PyQt6.QtWidgets import QApplication, QDialog, QMessageBox

from src.result_dialogs import _FixtureDialog, _ReviewDialog, _confirm_results, review_results
from src.result_tracker import ReviewItem
from tests.test_result_dialogs import fixture


APP = QApplication.instance() or QApplication([])


def proposal(bid, result, odds=1.85, stake=10):
    status = "Ready for review"
    if not result:
        status = "Needs review"
    return ReviewItem(bid, "Team A vs Team B", "Match: Team A", status, "Final score 2-1",
                      result, dict(provider="Test", api_provider="cito", fixture_id="id01",
                                   odds=odds, bet_amount=stake))


class ReviewDialogs(unittest.TestCase):
    def display(self, dialog):
        self.addCleanup(dialog.deleteLater)
        self.addCleanup(dialog.close)
        dialog.show()
        APP.processEvents()
        return dialog

    def test_priority_filter_clear_empty_and_deliberate_link(self):
        live = fixture("Team A", "Team B")
        live.status = "live"
        past = fixture("Team C", "Team D")
        past.status = "finished"
        upcoming = fixture("Team C", "Team E")
        upcoming.status = "scheduled"
        dialog = self.display(_FixtureDialog(None, [past, upcoming, live]))
        self.assertEqual(dialog.visible_fixtures, [live, upcoming, past])
        dialog.table.selectRow(0)
        dialog.status.setCurrentIndex(dialog.status.findData("scheduled"))
        self.assertFalse(dialog.link_button.isEnabled())
        self.assertEqual(dialog.visible_fixtures, [upcoming])
        dialog.search.setText("unmatched")
        self.assertTrue(dialog.empty.isVisible())
        self.assertFalse(dialog.table.isVisible())
        dialog.search.clear()
        dialog.table.cellDoubleClicked.emit(0, 4)
        self.assertIs(dialog.selected_fixture, upcoming)
        self.assertEqual(dialog.result(), QDialog.DialogCode.Accepted)

    def test_no_search_results_gives_recovery_without_selection(self):
        dialog = self.display(_FixtureDialog(None, []))
        self.assertTrue(dialog.empty.isVisible())
        self.assertIn("local date", dialog.empty.text())
        self.assertFalse(dialog.link_button.isVisible())
        dialog.accept()
        self.assertIsNone(dialog.selected_fixture)

    def test_group_switch_retains_selections_and_full_evidence(self):
        items = [proposal("winner", "Win"), proposal("manual", None),
                 proposal("loser", "Lose"), proposal("void", "Void")]
        items[1].note = "<no score> " + "A long note. " * 90 + "\nCheck the match."
        dialog = self.display(_ReviewDialog(None, items))
        table = dialog.table
        self.assertTrue(table.isRowHidden(1))
        self.assertEqual(table.item(0, 7).text(), "+€8.50")
        self.assertEqual(table.item(2, 7).text(), "−€10.00")
        self.assertEqual(table.item(3, 7).text(), "€0.00")
        for row in (0, 2, 3):
            table.item(row, 0).setCheckState(Qt.CheckState.Checked)
        self.assertIn("−€1.50", dialog.count.text())
        dialog.tabs.setCurrentIndex(1)
        self.assertFalse(table.isRowHidden(1))
        self.assertTrue(table.isRowHidden(0))
        self.assertFalse(dialog.apply_button.isVisible())
        self.assertIn(items[1].note, dialog.evidence.toPlainText())
        self.assertIn("cito", dialog.evidence.toPlainText())
        dialog.accept()
        self.assertFalse(dialog.accepted_items)
        dialog.tabs.setCurrentIndex(0)
        dialog.apply_button.click()
        self.assertEqual(dialog.accepted_items, [items[0], items[2], items[3]])

    def test_manual_only_group_cannot_settle(self):
        dialog = self.display(_ReviewDialog(None, [proposal("pending", None)]))
        self.assertEqual(dialog.tabs.currentIndex(), 1)
        self.assertFalse(dialog.apply_button.isVisible())
        self.assertTrue(dialog.table.isColumnHidden(0))
        self.assertTrue(dialog.table.isColumnHidden(7))

    def test_confirmation_is_explicit_and_defaults_to_cancel(self):
        items = [proposal("bet", "Win")]

        def accept_selection(dialog):
            dialog.table.item(0, 0).setCheckState(Qt.CheckState.Checked)
            dialog.accept()
            return dialog.result()

        def respond(box):
            self.assertIn("+€8.50", box.informativeText())
            self.assertIn("Match: Team A", box.detailedText())
            self.assertIs(box.defaultButton(), box.button(QMessageBox.StandardButton.Cancel))
            if confirm:
                button = next(b for b in box.buttons() if b.text() == "Confirm Settlement")
                button.click()
            else:
                box.defaultButton().click()

        with patch.object(_ReviewDialog, "exec", accept_selection), patch.object(QMessageBox, "exec", respond):
            confirm = False
            self.assertEqual(review_results(None, items), [])
            confirm = True
            self.assertEqual(review_results(None, items), items)

    def test_missing_stake_blocks_confirmation(self):
        with patch.object(QMessageBox, "warning") as warn:
            self.assertFalse(_confirm_results(None, [proposal("bet", "Win", stake=None)]))
            warn.assert_called_once()
