"""Export the filtered History view without database IDs or tracking metadata."""

import csv
from pathlib import Path
from tempfile import NamedTemporaryFile

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

try:
    from src.bet_validation import optional_number
except ModuleNotFoundError:
    from bet_validation import optional_number


_HEADERS = ("Date", "Sport", "Tournament", "Matchup", "Bet", "Timing",
            "Bookmaker", "Odds", "Stake (€)", "Result", "Profit (€)")


def _values(row):
    # Keep the original timestamp, including its timezone, in both formats.
    timing = {"LIVE": "Live", "NOT LIVE": "Pre-match"}.get(row[5], row[5])
    return (row[10], row[1], row[2], row[3], row[4], timing, row[11],
            optional_number(row[6]), optional_number(row[7]), row[8], optional_number(row[9]))


def _csv_value(value):
    # CSV has no text type. Escape formula prefixes only in text fields, so
    # losses remain usable numbers when the file is opened in a spreadsheet.
    if isinstance(value, str):
        prefix = value.lstrip().lstrip("\ufeff").lstrip()
        if prefix.startswith(("=", "+", "-", "@", "＝", "＋", "－", "＠")):
            return "'" + value
    return value


def _write_csv(path, rows):
    with path.open("w", encoding="utf-8-sig", newline="") as stream:
        writer = csv.writer(stream, quoting=csv.QUOTE_NONNUMERIC)
        writer.writerow(_HEADERS)
        for row in rows:
            writer.writerow(_csv_value(value) for value in _values(row))


def _write_excel(path, rows):
    workbook = Workbook()
    try:
        sheet = workbook.active
        sheet.title = "History"
        sheet.freeze_panes = "A2"
        sheet.append(_HEADERS)
        widths = (36, 16, 30, 40, 45, 16, 20, 14, 16, 14, 16)
        for cell, width in zip(sheet[1], widths):
            sheet.column_dimensions[cell.column_letter].width = width
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="243958")
        for index, row in enumerate(rows, start=2):
            for column, value in enumerate(_values(row), start=1):
                cell = sheet.cell(index, column, value)
                if isinstance(value, str):
                    # Preserve literal text even when it begins with "=".
                    cell.data_type = "s"
                elif column == 8:
                    cell.number_format = "0.00######"
                elif column in (9, 11):
                    cell.number_format = '#,##0.00" €";[Red]-#,##0.00" €"'
        sheet.auto_filter.ref = sheet.dimensions
        workbook.save(path)
    finally:
        workbook.close()


def export_history(path, rows):
    """Write all supplied rows in their current order, replacing only on success."""
    destination = Path(path)
    writer = {".csv": _write_csv, ".xlsx": _write_excel}.get(destination.suffix.lower())
    if writer is None:
        raise ValueError("Choose a .csv or .xlsx file for the history export.")
    with NamedTemporaryFile(dir=destination.parent, delete=False) as handle:
        temporary = Path(handle.name)
    try:
        writer(temporary, rows)
        temporary.replace(destination)
    finally:
        temporary.unlink(missing_ok=True)
