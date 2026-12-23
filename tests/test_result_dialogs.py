import os
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import unittest
from types import SimpleNamespace
from unittest.mock import patch

from PyQt6.QtCore import Qt
from PyQt6.QtWidgets import QApplication, QDialog

from datetime import datetime

from src.result_dialogs import _FixtureDialog, _ReviewDialog, _date_local, _date_utc, choose_fixture, review_results


APP = QApplication.instance() or QApplication([])


def fixture(a, b, provider="cito", tournament="IEM", date="2026-04-19T15:00:00+02:00"):
    return SimpleNamespace(team_a=a, team_b=b, provider=provider, sport="CS2",
                           tournament=tournament, scheduled_start=date)


def proposal(bet_id, result):
    status = "Needs review"
    if result:
        status = "Ready"
    return SimpleNamespace(bet_id=bet_id, matchup="Spirit vs Vitality", bet="Match: Vitality",
                           status=status, note="Final score: 0-3",
                           result=result, expected={"result": ""})


class TestResultDialogs(unittest.TestCase):
    def setUp(self):
        self.fixtures = [fixture("Spirit", "Vitality"), fixture("FaZe", "Astralis", "oddspapi", "BLAST")]
        self.dialogs = []

    def tearDown(self):
        for dialog in self.dialogs:
            dialog.close()
            dialog.deleteLater()
        APP.processEvents()

    def show(self, dialog):
        self.dialogs.append(dialog)
        dialog.show()
        APP.processEvents()
        return dialog

    def test_date_converts_offset_to_utc_and_rejects_naive_datetime(self):
        self.assertEqual(_date_utc("2026-04-19T15:00:00+02:00"), "2026-04-19 13:00 UTC")
        self.assertEqual(_date_utc("2026-04-19T15:00:00Z"), "2026-04-19 15:00 UTC")
        self.assertEqual(_date_utc("2026-04-19T15:00:00"), "Time zone unavailable")
        self.assertEqual(_date_utc("invalid"), "Time unavailable")

    def test_match_picker_displays_local_start_with_utc_tooltip(self):
        start = "2026-12-19T23:30:00+00:00"
        expected = datetime.fromisoformat(start).astimezone().strftime("%Y-%m-%d %H:%M")
        self.assertEqual(_date_local(start), expected)
        dialog = self.show(_FixtureDialog(None, [fixture("Sentinels", "FNATIC", date=start)]))
        self.assertEqual(dialog.table.horizontalHeaderItem(0).text(), "Start (local)")
        self.assertEqual(dialog.table.item(0, 0).text(), expected)
        self.assertEqual(dialog.table.item(0, 0).toolTip(), "2026-12-19 23:30 UTC")

    def test_match_picker_displays_and_filters_by_live_status(self):
        live, upcoming = self.fixtures
        live.status = "live"
        upcoming.status = "scheduled"
        dialog = self.show(_FixtureDialog(None, [live, upcoming]))
        self.assertEqual(dialog.table.horizontalHeaderItem(1).text(), "Status")
        self.assertEqual(dialog.table.item(0, 1).text(), "Live")
        self.assertEqual(dialog.table.item(1, 1).text(), "Upcoming")
        dialog.search.setText("live")
        self.assertEqual(dialog.visible_fixtures, [live])

    def test_no_fixture_is_automatically_selected_and_filter_clears_selection(self):
        dialog = self.show(_FixtureDialog(None, self.fixtures))
        self.assertEqual(dialog.table.rowCount(), 2)
        self.assertFalse(dialog.link_button.isEnabled())
        dialog.accept()
        self.assertIsNone(dialog.selected_fixture)
        self.assertNotEqual(dialog.result(), QDialog.DialogCode.Accepted)
        dialog.table.selectRow(0)
        self.assertTrue(dialog.link_button.isEnabled())
        dialog.search.setText("astralis blast")
        self.assertEqual(dialog.table.rowCount(), 1)
        self.assertFalse(dialog.link_button.isEnabled())
        dialog.table.selectRow(0)
        self.assertTrue(dialog.link_button.isEnabled())
        dialog.link_button.click()
        self.assertIs(dialog.selected_fixture, self.fixtures[1])
        self.assertEqual(dialog.result(), QDialog.DialogCode.Accepted)

    def test_cancelling_fixture_selection_returns_none(self):
        with patch.object(_FixtureDialog, "exec", return_value=QDialog.DialogCode.Rejected):
            self.assertIsNone(choose_fixture(None, self.fixtures))

    def test_review_results_selects_only_checked_valid_proposals(self):
        items = [proposal("winner", "Win"), proposal("unknown", None), proposal("loser", "Lose")]
        dialog = self.show(_ReviewDialog(None, items))
        self.assertFalse(dialog.apply_button.isEnabled())
        for row in range(3):
            self.assertEqual(dialog.table.item(row, 0).checkState(), Qt.CheckState.Unchecked)
        self.assertFalse(dialog.table.item(1, 0).flags() & Qt.ItemFlag.ItemIsUserCheckable)
        self.assertFalse(dialog.table.item(1, 0).flags() & Qt.ItemFlag.ItemIsEnabled)
        dialog.table.item(1, 0).setCheckState(Qt.CheckState.Checked)
        self.assertFalse(dialog.apply_button.isEnabled())
        dialog.table.item(0, 0).setCheckState(Qt.CheckState.Checked)
        dialog.table.item(2, 0).setCheckState(Qt.CheckState.Checked)
        self.assertTrue(dialog.apply_button.isEnabled())
        dialog.apply_button.click()
        self.assertEqual(dialog.accepted_items, [items[0], items[2]])
        self.assertEqual(dialog.result(), QDialog.DialogCode.Accepted)

    def test_review_cancellation_returns_empty_list(self):
        with patch.object(_ReviewDialog, "exec", return_value=QDialog.DialogCode.Rejected):
            self.assertEqual(review_results(None, [proposal("winner", "Win")]), [])


if __name__ == "__main__":
    unittest.main()
