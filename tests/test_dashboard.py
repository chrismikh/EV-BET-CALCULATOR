import os
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from datetime import date, datetime
import unittest

from PyQt6.QtCore import QDate, Qt
from PyQt6.QtTest import QTest
from PyQt6.QtWidgets import QApplication

from src import stats_metrics as metrics
from src.data_processing import load_bet_snapshot
from src.main_window import MainWindow
from src.result_identity import market_description
from src.result_tracker import fixture_metadata
from src.smoke_test import _FIXTURE, _OfflineDatabase


APP = QApplication.instance() or QApplication([])


def row(key, stamp="2026-03-01", profit=10, result="Win", stake=10, odds=2,
        pick="Match: A", book="Test", timing="LIVE", sport="CS2"):
    return (key, sport, "IEM", "A vs B", pick, timing, odds, stake, result, profit, stamp, book)


class StatisticsTests(unittest.TestCase):
    def test_denominators_and_missing_data(self):
        data = metrics.snapshot(metrics.prepare([
            row("win"), row("lose", profit=-40, result="Lose", stake=40),
            row("void", profit=999, result="Void"), row("pending", profit=999, result="", stake=25),
            row("unknown", profit=None, odds=None), row("free", stamp="invalid", stake=None, profit=15),
        ], {}))
        stats = data["overall"]
        self.assertEqual(stats["settled_bets"], 5)
        self.assertEqual(stats["win_rate"], .75)
        self.assertEqual(stats["profit"], -15)
        self.assertEqual(stats["roi"], -.6)
        self.assertEqual(stats["wagered"], 85)
        self.assertEqual(stats["avg_stake"], 21.25)
        self.assertEqual(stats["avg_odds"], 2)
        self.assertEqual(stats["largest_win"], 15)
        self.assertEqual(stats["largest_loss"], -40)
        self.assertEqual(stats["undated"], 1)
        self.assertEqual(stats["missing_profit"], 1)
        self.assertEqual(metrics.series(data["events"], "Daily")[0].total, -30)

    def test_intraday_drop_ties_and_calendar_buckets(self):
        # Sunday to Monday, followed by two inactive months.
        rows = [row("a", "2026-03-01T10:00", 30),
                row("b", "2026-03-01T11:00", -50, "Lose"),
                row("c", "2026-03-01T11:00", 15),
                row("d", "2026-03-02", 10), row("e", "2026-06-02", 10)]
        data = metrics.snapshot(metrics.prepare(rows[::-1], {}))
        self.assertEqual(data["overall"]["drawdown"], 35)
        daily = metrics.series(data["events"], "Daily")
        self.assertEqual([p.total for p in daily], [-5, 5, 15])
        self.assertEqual(daily[0].count, 3)
        weeks = metrics.series(data["events"], "Weekly")
        self.assertEqual(weeks[0].period, date(2026, 2, 23))
        self.assertEqual(weeks[1].period, date(2026, 3, 2))
        months = metrics.series(data["events"], "Monthly")
        self.assertEqual(months[1].index - months[0].index, 3)
        self.assertEqual([p.change for p in months], [5, 10])
        self.assertEqual(months[-1].total, data["overall"]["profit"])

    def test_fractional_returns_and_local_time(self):
        rows = [row("a", "2026-01-01", .1), row("b", "2026-01-02", .2),
                row("c", "2026-01-03", -.3, "Lose")]
        data = metrics.snapshot(metrics.prepare(rows, {}))
        self.assertEqual(data["overall"]["profit"], 0)
        self.assertEqual(metrics.series(data["events"], "Daily")[-1].total, 0)
        stamp = "2026-10-10T23:59:00+00:00"
        self.assertEqual(metrics.local_stamp(stamp), datetime.fromisoformat(stamp).astimezone().replace(tzinfo=None))

    def test_groups_preserve_total_and_only_credit_identified_teams(self):
        pick = market_description(_FIXTURE, "rounds_b", "over", 1, 10.5)
        meta = fixture_metadata(_FIXTURE, "rounds_b", "over", 1, 10.5)
        rows = [row("linked", pick=pick, odds=1.2), row("changed", pick="custom", odds=1.5),
                row("legacy", pick="1st Map: +1.5 B (incl. OT)", odds=2, sport="CStwo"),
                row("draw", pick="Match 1x2: Draw", odds=3, timing="NOT LIVE"),
                row("total", pick="Total maps: Under 2.5", odds=5, book=" test "),
                row("winner", pick="Match: A", odds=None)]
        bets = metrics.prepare(rows, {"linked": meta, "changed": meta})
        self.assertEqual(bets[0].market, "Team rounds incl. OT")
        self.assertEqual(bets[1].market, "Custom / unclassified")
        self.assertEqual([b.team for b in bets], ["B", "No identified team", "B",
                                                 "No identified team", "No identified team", "A"])
        self.assertEqual(len(metrics.group_records(bets, "Bookmakers")), 1)
        self.assertEqual(len(metrics.group_records(bets, "Sports")), 1)
        self.assertEqual(tuple(metrics.group_records(bets, "Odds ranges")), metrics.ODDS_BANDS)
        for group in metrics.GROUPS:
            parts = metrics.group_records(bets, group)
            self.assertEqual(sum(metrics.summarize(part)["profit"] for part in parts.values()), 60, group)


class DashboardTests(unittest.TestCase):
    def setUp(self):
        self.db = _OfflineDatabase()
        self.win = MainWindow(self.db)
        self.win._apply_snapshot(load_bet_snapshot(self.db))
        self.win.show_statistics_panel()

    def tearDown(self):
        self.win.close()
        self.win.deleteLater()
        APP.processEvents()

    def publish(self, rows):
        self.db.fetch_bet_snapshot_records = lambda force_refresh=False: (rows, {})
        self.win._apply_snapshot(load_bet_snapshot(self.db))

    def test_recorded_presets_and_inclusive_custom_range(self):
        w = self.win
        today = QDate.currentDate()
        self.publish([row(str(i), today.addDays(-i).toString("yyyy-MM-dd"))
                      for i in (-1, 0, 6, 7, 29, 30, 89, 90)])
        for days, number in [(7, 2), (30, 4), (90, 6)]:
            w.stats_range.setCurrentText(f"Last {days} days")
            self.assertEqual(w.stats_cards["Settled bets"][0].text(), str(number))
        w.stats_from_date_filter.setDate(today.addDays(-7))
        w.stats_to_date_filter.setDate(today.addDays(-6))
        w.stats_range.setCurrentText("Custom")
        self.assertEqual(w.stats_cards["Total profit"][0].text(), "+€20.00")
        w.stats_to_date_filter.setDate(today.addDays(-8))
        w._update_statistics_panel_content()
        self.assertIn("end date", w.stats_empty.text())
        self.assertFalse(w.profit_chart.points)
        w._reset_statistics_filters()
        self.assertEqual(w.stats_cards["Settled bets"][0].text(), "8")

    def test_breakdown_filter_search_sort_and_reset(self):
        w = self.win
        for group in metrics.GROUPS:
            w.stats_group.setCurrentText(group)
            self.assertEqual(sum(int(w.stats_table.item(i, 1).text()) for i in range(w.stats_table.rowCount())), 2)
        w.stats_group.setCurrentText("Teams")
        w.stats_table.horizontalHeader().setSortIndicator(6, Qt.SortOrder.AscendingOrder)
        self.assertEqual(w.stats_table.item(0, 0).text(), "B · CS2")
        w.stats_table.cellDoubleClicked.emit(0, 0)
        self.assertEqual(w.stats_cards["Settled bets"][0].text(), "0")
        self.assertEqual(w.stats_cards["Settled ROI"][0].text(), "—")
        self.assertEqual(w.stats_extras["Total wagered"].text(), "€10.00")
        self.assertFalse(w.profit_chart.points)
        w.stats_search_filter.setText("unmatched")
        w._update_statistics_panel_content()
        self.assertEqual(w.stats_table.rowCount(), 0)
        self.assertEqual(w.stats_focus.currentText(), "B · CS2")
        w._reset_statistics_filters()
        self.assertEqual(w.stats_table.rowCount(), 2)
        self.assertEqual(w.stats_extras["Total wagered"].text(), "€20.00")

    def test_chart_keyboard_and_interval_change(self):
        w = self.win
        self.publish([row("first", "2026-02-13"), row("second", "2026-02-14", -20, "Lose")])
        chart = w.profit_chart
        QTest.keyClick(chart, Qt.Key.Key_Right)
        self.assertIn("13 Feb 2026", chart.readout.text())
        QTest.keyClick(chart, Qt.Key.Key_Right)
        self.assertIn("14 Feb 2026", chart.readout.text())
        w.stats_interval.setCurrentText("Monthly")
        self.assertIsNone(chart.active)
        self.assertEqual(len(chart.points), 1)
        self.assertEqual(chart.points[0].total, -10)
        self.assertEqual(w.stats_extras["Max drawdown"].text(), "€20.00")
