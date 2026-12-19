"""Offline self-test used to verify the actual packaged executable."""

import json
from io import BytesIO
from pathlib import Path
import traceback

from PyQt6.QtCore import QTimer
from PyQt6.QtGui import QIcon

try:
    from src.main_window import MainWindow
    from src.paths import APP_VERSION
    from src.utils import resource_path
except ModuleNotFoundError:
    from main_window import MainWindow
    from paths import APP_VERSION
    from utils import resource_path


class _OfflineDatabase:
    def fetch_all_bets(self, force_refresh=False):
        return [
            ("settled", "CS2", "IEM", "A vs B", "Match: A", "LIVE", 2.0, 10.0, "Win", 10.0, "2026-11-01T12:00:00", "Test"),
            ("pending", "CS2", "IEM", "A vs B", "Match: B", "NOT LIVE", 3.0, 10.0, "", 0.0, "2026-11-01T12:01:00", "Test"),
        ]

    def close(self):
        pass


def run_smoke_test(app, output_path):
    window = MainWindow(_OfflineDatabase())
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
            assert "Break-even win rate 50.00%" in window.compare_result.text()
            assert "Sample size 1" in window.compare_result.text()
            assert window.table.item(0, 4).text() == "1"
            window.show_statistics_panel()
            assert window._statistics_snapshot["overall"]["total_bets"] == 2
            assert window._statistics_snapshot["overall"]["roi"] == 1.0
            assert window._statistics_snapshot["overall"]["roi_count"] == 1
            assert not window.stats_use_from_date.isChecked()
            window.stats_search_filter.setText("no matching records")
            window._update_statistics_panel_content()
            assert window._statistics_snapshot["overall"]["total_bets"] == 0
            window.show_pending_bets_panel()
            assert window.pending_cards_layout.count() == 1
            window.show_add_bet_panel()
            window.form_sport.setCurrentText("CS2")
            assert window.form_tournament.findText("IEM") >= 0
            assert window.form_provider.findText("Test") >= 0
            assert window.form_matchup_team_b.findText("B") >= 0
            window.form_matchup_team_a.setCurrentText("A")
            window.form_matchup_team_b.setCurrentText("B")
            window.btn_pick_team_b.click()
            assert window.form_bet.text() == "Match: B"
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
            for name in ("sun.svg", "moon.svg", "refresh-cw.svg", "arrow-up-white.svg", "arrow-up-black.svg", "arrow-down-white.svg", "arrow-down-black.svg"):
                icon = QIcon(resource_path("icons/" + name))
                assert not icon.pixmap(16, 16).isNull(), f"Missing or unreadable icon: {name}"
                icons.append(name)
            result["checks"] = ["background refresh", "EV table", "single historical odds and sample size", "statistics and ROI", "empty search", "pending cards", "database autocomplete and match winner", "HTTPS certificates", "cryptography", "Excel import", "SVG icons"]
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
