"""Offline self-test used to verify the actual packaged executable."""

import json
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
import traceback

from PyQt6.QtCore import QTimer
from PyQt6.QtGui import QIcon

try:
    from src.main_window import MainWindow
    from src.dialogs import SettingsDialog, ImportReview
    from src.result_settings import ResultSettings
    from src.workbook import write_workbook, preview_workbook
    from src.paths import APP_VERSION
    from src.result_providers import Fixture, FixtureResult
    from src.result_tracker import fixture_metadata
    from src.settlement_engine import grade_result
    from src.utils import resource_path
except ModuleNotFoundError:
    from main_window import MainWindow
    from dialogs import SettingsDialog, ImportReview
    from result_settings import ResultSettings
    from workbook import write_workbook, preview_workbook
    from paths import APP_VERSION
    from result_providers import Fixture, FixtureResult
    from result_tracker import fixture_metadata
    from settlement_engine import grade_result
    from utils import resource_path


_FIXTURE = Fixture("cito", "test-fixture", "cs2", "IEM", "A", "B", "1", "2", "2026-11-01T12:00:00+00:00", best_of=3)


class _OfflineDatabase:
    def fetch_all_bets(self, force_refresh=False):
        return [
            ("settled", "CS2", "IEM", "A vs B", "Match: A", "LIVE", 2.0, 10.0, "Win", 10.0, "2026-11-01T12:00:00", "Test"),
            ("pending", "CS2", "IEM", "A vs B", "Match: B", "NOT LIVE", 3.0, 10.0, "", 0.0, "2026-11-01T12:01:00", "Test"),
        ]

    def close(self):
        pass

    def fetch_bet_snapshot_records(self, force_refresh=False):
        return self.fetch_all_bets(force_refresh), {"pending": fixture_metadata(_FIXTURE, "match_winner", "b")}


def run_smoke_test(app, output_path):
    settings = ResultSettings(path=Path(output_path).with_suffix(".test-keys"), environ={})
    window = MainWindow(_OfflineDatabase(), result_settings=settings)
    result = {"version": APP_VERSION, "ok": False}
    done = False
    timer = QTimer()

    def finish(error=None):
        nonlocal done
        if done:
            return
        done = True
        timer.stop()
        if error:
            result["error"] = error
        else:
            result["ok"] = True
        Path(output_path).write_text(json.dumps(result, indent=2), encoding="utf-8")
        window.close()
        app.exit(0 if result["ok"] else 1)

    def check():
        if window._jobs:
            return
        try:
            assert len(window.all_bets) == 2, "background refresh did not publish the test records"
            assert window.table.rowCount() == 1, "settled EV table was not populated"
            window.entry_odds_a.setText("2.00")
            assert window.card_a.break_even.text() == "50.00%"
            assert "1 bet" in window.card_a.message.text()
            window.targets.button(1).click()
            window.table.cellClicked.emit(0, 0)
            assert window.card_b.ev.text() == window.card_a.ev.text() == "+1.96%"
            assert "A + B" in window.table.item(0, 0).text()
            window.minimum_sample.setCurrentIndex(1)
            assert window.table.isRowHidden(0)
            window.minimum_sample.setCurrentIndex(0)
            assert not window.table.isRowHidden(0)
            assert window.table.item(0, 4).text() == "1"
            window.show_statistics_panel()
            assert window._statistics_snapshot["overall"]["total_bets"] == 2
            assert window._statistics_snapshot["overall"]["roi"] == 1.0
            assert window._statistics_snapshot["overall"]["roi_count"] == 1
            assert window.stats_range.currentText() == "All time"
            assert window.profit_chart.points[-1].total == 10.0
            window.stats_interval.setCurrentText("Monthly")
            window.stats_group.setCurrentText("Bookmakers")
            assert window.stats_table.item(0, 0).text() == "Test"
            assert window.profit_chart.points[-1].total == 10.0
            window.stats_search_filter.setText("no matching records")
            window._update_statistics_panel_content()
            assert window._statistics_snapshot["overall"]["total_bets"] == 0
            window.show_pending_bets_panel()
            assert window.pending_page.table.rowCount() == 1
            window.show_history_panel()
            assert window.history_page.table.rowCount() == 1
            window.show_pending_bets_panel()
            window.pending_page.cards_toggle.click()
            assert window.pending_page.grid.count() == 1
            pending = next(row for row in window.all_bets if row[0] == "pending")
            window._edit_pending_bet(pending)
            assert window.form_market_type.currentData() == "match_winner"
            assert window.form_market_side.currentData() == "b"
            assert window.form_bet.isReadOnly()
            window.form_market_type.setCurrentIndex(window.form_market_type.findData("map_winner"))
            window.form_market_period.setCurrentIndex(window.form_market_period.findData(2))
            assert window.form_bet.text() == "2nd Map: B"
            metadata = fixture_metadata(_FIXTURE, "map_winner", "b", 2)
            metadata["sport"] = "cs2"
            proposal = grade_result(metadata, FixtureResult(_FIXTURE, "finished", (1, 2), {2: (10, 13)}))
            assert proposal.result == "Win"
            live = FixtureResult(_FIXTURE, "live", map_scores={2: (10, 13)})
            assert grade_result(metadata, live).result == "Win"
            assert grade_result(dict(metadata, market_type="match_winner", period_number=None), live).result is None
            window.form_market_type.setCurrentIndex(window.form_market_type.findData("match_handicap"))
            window.form_market_line.setCurrentIndex(window.form_market_line.findData(1.5))
            assert window.form_bet.text() == "Match: +1.5 B"
            handicap = dict(fixture_metadata(_FIXTURE, "match_handicap", "b", line=1.5), sport="cs2")
            early = FixtureResult(_FIXTURE, "live", map_scores={1: (9, 13)}, best_of=3, completed_maps_score=(0, 1))
            assert grade_result(handicap, early).result == "Win"
            assert grade_result(dict(handicap, selected_side="a", line=-1.5), early).result == "Lose"
            window.form_market_type.setCurrentIndex(window.form_market_type.findData("maps_total"))
            window.form_market_line.setCurrentIndex(window.form_market_line.findData(2.5))
            window.form_market_side.setCurrentIndex(window.form_market_side.findData("over"))
            assert window.form_bet.text() == "Total maps: Over 2.5"
            total = dict(fixture_metadata(_FIXTURE, "maps_total", "over", line=2.5), sport="cs2")
            split = FixtureResult(_FIXTURE, "live", map_scores={1: (9, 13), 2: (13, 9)},
                                  best_of=3, completed_maps_score=(1, 1))
            assert grade_result(total, early).result is None
            assert grade_result(total, split).result == "Win"
            assert grade_result(dict(total, selected_side="under"), split).result == "Lose"
            window.form_market_type.setCurrentIndex(window.form_market_type.findData("map_total"))
            window.form_market_period.setCurrentIndex(window.form_market_period.findData(2))
            window.form_market_line.setCurrentIndex(window.form_market_line.findData(20.5))
            window.form_market_side.setCurrentIndex(window.form_market_side.findData("over"))
            assert window.form_bet.text() == "2nd Map: Over 20.5 rounds (incl. OT)"
            rounds = dict(fixture_metadata(_FIXTURE, "map_total", "over", period=2, line=20.5), sport="cs2")
            ongoing = FixtureResult(_FIXTURE, "live", best_of=3, map_scores={1: (13, 9)}, live_map_scores={2: (11, 8)})
            assert grade_result(rounds, ongoing).result == "Win"
            assert grade_result(dict(rounds, selected_side="under"), ongoing).result == "Lose"
            assert grade_result(dict(rounds, market_type="map_handicap", selected_side="a", line=4.5), ongoing).result == "Win"
            # Finish the simulated edit without showing a discard prompt.
            window._reset_form_to_add_mode()
            window.show_add_bet_panel()
            window.form_sport.setCurrentText("CS2")
            assert window.form_tournament.findText("IEM") >= 0
            assert window.form_provider.findText("Test") >= 0
            assert window.form_matchup_team_b.findText("B") >= 0
            window.form_matchup_team_a.setCurrentText("A")
            window.form_matchup_team_b.setCurrentText("B")
            window.btn_pick_team_b.click()
            assert window.form_bet.text() == "Match: B"
            dialog = SettingsDialog(window)
            assert dialog.tabs.count() == 4 and not dialog.btn_reset_db.isEnabled()
            dialog.density.setCurrentText("Compact")
            assert window.pending_page.table.verticalHeader().defaultSectionSize() == 36
            assert window.form_bet.text() == "Match: B"
            dialog.close()
            dialog.deleteLater()
            with TemporaryDirectory() as temp:
                path = Path(temp) / "all-bets.xlsx"
                write_workbook(path, window.db.fetch_bet_snapshot_records())
                review = ImportReview(window, preview_workbook(path, window.all_bets))
                assert not review.records
                review.include.setChecked(True)
                assert len(review.records) == 2
                review.deleteLater()
            import certifi
            from cryptography.hazmat.primitives import hashes
            from openpyxl import Workbook, load_workbook
            assert Path(certifi.where()).is_file(), "HTTPS certificate bundle is missing"
            digest = hashes.Hash(hashes.SHA256())
            digest.update(b"release self-test")
            assert len(digest.finalize()) == 32, "cryptography backend is unavailable"
            workbook = Workbook()
            workbook.active["A1"] = "Import test"
            stream = BytesIO()
            workbook.save(stream)
            workbook.close()
            stream.seek(0)
            imported = load_workbook(stream, read_only=True, data_only=True)
            assert imported.active["A1"].value == "Import test", "Excel import backend is unavailable"
            imported.close()
            icons = []
            for name in ("tick.svg", "sun.svg", "moon.svg", "refresh-cw.svg", "arrow-up-white.svg", "arrow-up-black.svg", "arrow-down-white.svg", "arrow-down-black.svg"):
                icon = QIcon(resource_path("icons/" + name))
                assert not icon.pixmap(16, 16).isNull(), f"Missing or unreadable icon: {name}"
                icons.append(name)
            result["checks"] = ["background refresh", "EV table", "side-by-side EV and sample filters", "statistics, ROI, profit trend and bookmaker breakdown", "empty search", "pending list and cards", "history", "linked match and map winner", "series map handicap and total maps", "live round handicap and totals", "database autocomplete and match winner", "HTTPS certificates", "cryptography", "Excel import", "SVG icons"]
            result["checks"].extend(["settings and draft protection", "Excel export and duplicate review"])
            result["icons"] = icons
        except Exception:
            finish(traceback.format_exc())
        else:
            finish()

    window.refresh_data(force=True)
    timer.timeout.connect(check)
    timer.start(10)
    QTimer.singleShot(15000, lambda: finish("Self-test timed out"))
    return app.exec()
