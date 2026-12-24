import os
import unittest
from unittest.mock import patch

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PyQt6.QtWidgets import QApplication, QDialog, QMessageBox

from src.settlement_dialog import _SettlementDialog, choose_settlement


APP = QApplication.instance() or QApplication([])
ROW = ("id", "CS2", "IEM", "A vs B", "Match: <A>", "LIVE", 1.75, 10, "", 0, "2026-12-01", "Test")


class SettlementDialogTests(unittest.TestCase):
    def dialog(self, amount=10):
        dlg = _SettlementDialog(None, (*ROW[:7], amount, *ROW[8:]))
        self.addCleanup(dlg.deleteLater)
        return dlg

    def test_selecting_and_changing_result_requires_confirmation(self):
        dlg = self.dialog()
        self.assertFalse(dlg.confirm.isEnabled())
        win, lose, void = dlg.outcomes.buttons()
        win.click()
        self.assertIn("+€7.50", dlg.preview.text())
        lose.click()
        self.assertIn("−€10.00", dlg.preview.text())
        void.click()
        self.assertIn("€0.00", dlg.preview.text())
        self.assertIsNone(dlg.choice)
        dlg.confirm.click()
        self.assertEqual(dlg.choice, ("Void", 10))

    def test_missing_stake_validation_and_decimal_comma(self):
        dlg = self.dialog(None)
        win, lose, void = dlg.outcomes.buttons()
        win.click()
        for value in ("", "NaN", "inf", "0", "-2", "wrong", "1.555", "1000001"):
            dlg.stake.setText(value)
            self.assertFalse(dlg.confirm.isEnabled())
        void.click()
        self.assertTrue(dlg.confirm.isEnabled())
        self.assertFalse(dlg.stake.isEnabled())
        lose.click()
        self.assertFalse(dlg.confirm.isEnabled())
        self.assertTrue(dlg.stake.isEnabled())
        dlg.stake.setText("15,25")
        self.assertIn("−€15.25", dlg.preview.text())
        dlg.confirm.click()
        self.assertEqual(dlg.choice, ("Lose", 15.25))

    def test_delete_is_separate_and_defaults_to_no(self):
        dlg = self.dialog()
        with patch.object(QMessageBox, "warning", return_value=QMessageBox.StandardButton.No) as warning:
            dlg.delete.click()
            self.assertIn("A vs B", warning.call_args.args[2])
            self.assertIn("&lt;A&gt;", warning.call_args.args[2])
            self.assertEqual(warning.call_args.args[-1], QMessageBox.StandardButton.No)
            self.assertIsNone(dlg.choice)
            self.assertFalse(dlg.confirm.isEnabled())
            warning.return_value = QMessageBox.StandardButton.Yes
            dlg.delete.click()
        self.assertEqual(dlg.choice, ("Delete", 10))
        self.assertEqual(dlg.result(), QDialog.DialogCode.Accepted)

    def test_cancel_or_unconfirmed_close_returns_no_action(self):
        for result in (QDialog.DialogCode.Rejected, QDialog.DialogCode.Accepted):
            with patch.object(QDialog, "exec", return_value=result):
                self.assertIsNone(choose_settlement(None, ROW))
