import csv
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

from openpyxl import load_workbook

from src.history_export import export_history


_ROWS = [
    ("private-id", "CS2", "Köln, Germany", "Å vs Б", "=1+2", "NOT LIVE",
     1.8765, 10.25, "Lose", -10.25, "2026-12-23T12:15:03.123+02:00", " @book"),
    ("other-id", "Football", "Cup", "A vs B", "Winner: A", "LIVE",
     2.0, None, "Void", 0.0, "2025-01-01T10:00:00Z", "Book"),
]


class HistoryExportTests(unittest.TestCase):
    def setUp(self):
        directory = TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.directory = Path(directory.name)

    def test_csv_preserves_order_unicode_and_negative_numbers(self):
        output = self.directory / "history.CSV"
        export_history(str(output), iter(_ROWS))
        with output.open(encoding="utf-8-sig", newline="") as stream:
            headers, first, second = csv.reader(stream)
        self.assertEqual(headers[8], "Stake (€)")
        self.assertEqual(first, [_ROWS[0][10], "CS2", "Köln, Germany", "Å vs Б",
                                 "'=1+2", "Pre-match", "' @book", "1.8765", "10.25", "Lose", "-10.25"])
        self.assertEqual(second[0], _ROWS[1][10])
        self.assertEqual(second[8], "")
        self.assertEqual(float(second[10]), 0)

    def test_excel_preserves_literal_text_and_numeric_cells(self):
        output = self.directory / "history.xlsx"
        export_history(output, _ROWS)
        book = load_workbook(output)
        self.addCleanup(book.close)
        sheet = book["History"]
        self.assertEqual(sheet.auto_filter.ref, "A1:K3")
        self.assertEqual(sheet["E2"].data_type, "s")
        self.assertEqual(sheet["E2"].value, "=1+2")
        self.assertEqual(sheet["G2"].value, " @book")
        self.assertEqual(sheet["D2"].value, "Å vs Б")
        self.assertEqual(sheet["A2"].value, _ROWS[0][10])
        self.assertEqual(sheet["A3"].value, _ROWS[1][10])
        self.assertEqual(sheet["H2"].value, 1.8765)
        self.assertEqual(sheet["I2"].value, 10.25)
        self.assertIsNone(sheet["I3"].value)
        self.assertEqual(sheet["K2"].value, -10.25)
        self.assertEqual(sheet["K3"].value, 0)
        for row in sheet.values:
            self.assertNotIn("private-id", row)
            self.assertNotIn("other-id", row)

    def test_interrupted_export_keeps_existing_file(self):
        def interrupted():
            yield _ROWS[0]
            raise RuntimeError("interrupted")

        output = self.directory / "history.csv"
        output.write_bytes(b"original")
        with self.assertRaises(RuntimeError):
            export_history(output, interrupted())
        self.assertEqual(output.read_bytes(), b"original")
        self.assertEqual(list(self.directory.iterdir()), [output])

    def test_unsupported_format_is_not_created(self):
        output = self.directory / "history.xls"
        with self.assertRaises(ValueError):
            export_history(output, _ROWS)
        self.assertFalse(output.exists())
