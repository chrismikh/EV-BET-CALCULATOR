"""Background tasks for database snapshots, mutations, and spreadsheet imports."""
from __future__ import annotations

from collections import Counter
import hashlib
import json
from PyQt6.QtCore import QObject, pyqtSignal, pyqtSlot

try:
    from src.database import BulkWriteError
    from src.data_processing import load_bet_snapshot
    from src.bet_validation import normalize_bet
except ModuleNotFoundError:
    from database import BulkWriteError
    from data_processing import load_bet_snapshot
    from bet_validation import normalize_bet


class TaskWorker(QObject):
    finished = pyqtSignal(bool, str, object)

    def __init__(self, operation):
        super().__init__()
        self.operation = operation

    @pyqtSlot()
    def run(self):
        try:
            result = self.operation()
        except Exception as exc:
            self.finished.emit(False, str(exc), None)
        else:
            self.finished.emit(True, "", result)


class RefreshWorker(TaskWorker):
    def __init__(self, db, force_refresh_network=False):
        super().__init__(lambda: load_bet_snapshot(db, force_refresh_network))


class MigrationWorker(QObject):
    """Validate an entire workbook, then import it in retry-safe atomic batches."""
    progress = pyqtSignal(int, int)
    finished = pyqtSignal(bool, str, int, int, int)

    def __init__(self, file_path, db):
        super().__init__()
        self.file_path = file_path
        self.db = db

    def _read_records(self):
        with open(self.file_path, "rb") as source:
            return self._read_workbook(source)

    def _read_workbook(self, source):
        import openpyxl
        wb = openpyxl.load_workbook(source, read_only=True, data_only=True)
        try:
            if "MATCHBET" not in wb.sheetnames:
                raise ValueError("Sheet 'MATCHBET' not found in the workbook.")
            records = []
            occurrences = Counter()
            keys = ("sport", "tournament", "matchup", "bet", "live_status", "odds", "bet_amount", "result", "profit", "provider")
            rows = wb["MATCHBET"].iter_rows(min_row=2, values_only=True)
            try:
                for row_number, row in enumerate(rows, 2):
                    if not row or not str(row[0] or "").strip():
                        continue
                    raw = dict(zip(keys, row))
                    raw["provider"] = raw.get("provider") or "BetBy"
                    try:
                        data = normalize_bet(raw)
                    except ValueError as exc:
                        raise ValueError(f"Row {row_number}: {exc}") from exc
                    canonical = json.dumps(data, sort_keys=True, ensure_ascii=False, allow_nan=False)
                    occurrence = occurrences[canonical]
                    occurrences[canonical] += 1
                    # Repeated identical rows within a sheet remain separate bets.
                    digest = hashlib.sha256(f"{canonical}\n{occurrence}".encode("utf-8")).hexdigest()
                    records.append(("import_" + digest, data))
            finally:
                rows.close()
            return records
        finally:
            wb.close()

    @pyqtSlot()
    def run(self):
        completed = []
        try:
            records = self._read_records()
            completed = self.db.import_bets(records, self.progress.emit)
        except Exception as exc:
            if isinstance(exc, BulkWriteError):
                completed = exc.completed
            settled = sum(bool(data["result"]) for _, data in completed)
            self.finished.emit(False, str(exc), len(completed), settled, len(completed) - settled)
        else:
            settled = sum(bool(data["result"]) for _, data in completed)
            self.finished.emit(True, "", len(completed), settled, len(completed) - settled)
