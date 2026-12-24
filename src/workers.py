"""Background tasks for database snapshots, mutations, and spreadsheet imports."""
from __future__ import annotations

from PyQt6.QtCore import QObject, pyqtSignal, pyqtSlot

try:
    from src.database import BulkWriteError
    from src.data_processing import load_bet_snapshot
    from src.workbook import preview_workbook, import_records
except ModuleNotFoundError:
    from database import BulkWriteError
    from data_processing import load_bet_snapshot
    from workbook import preview_workbook, import_records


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

    def __init__(self, file_path, db, reviewed=None):
        super().__init__()
        self.file_path = file_path
        self.db = db
        self.reviewed = reviewed

    def _read_records(self):
        if self.reviewed is not None:
            return self.reviewed
        return import_records(preview_workbook(self.file_path))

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
