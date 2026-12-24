"""MATCHBET template, full bet export and read-only import preview."""
from collections import Counter
from dataclasses import dataclass
import hashlib
import json
from pathlib import Path
from tempfile import NamedTemporaryFile

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation

try:
    from src.bet_validation import normalize_bet, TRACKING_FIELDS
except ModuleNotFoundError:
    from bet_validation import normalize_bet, TRACKING_FIELDS


FIELDS = ("sport", "tournament", "matchup", "bet", "live_status", "odds", "bet_amount",
          "result", "profit", "provider")
HEADERS = ("Sport", "Tournament", "Matchup", "Bet", "Live status", "Odds", "Bet amount",
           "Result", "Profit", "Provider")


def values(row):
    return (*row[1:10], row[11])


def write_workbook(path, snapshot=None):
    """Export all records or a blank template. First ten columns are importable."""
    path = Path(path)
    wb = Workbook()
    sheet = wb.active
    sheet.title = "MATCHBET"
    sheet.freeze_panes = "A2"
    headers = list(HEADERS)
    extra = []
    if snapshot is not None:
        records, metadata = snapshot
        extra = sorted({key for meta in metadata.values() for key in meta if key in TRACKING_FIELDS})
        headers.extend(["Recorded at", "Bet ID", *extra])
    sheet.append(headers)
    widths = (18, 30, 38, 48, 16, 12, 16, 12, 14, 22)
    for index, cell in enumerate(sheet[1]):
        width = 32
        if index < len(widths):
            width = widths[index]
        sheet.column_dimensions[cell.column_letter].width = width
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="243958")
    for col, options in (("E", "LIVE,NOT LIVE"), ("H", "Win,Lose,Void")):
        validation = DataValidation(type="list", formula1=f'"{options}"', allow_blank=True)
        validation.showErrorMessage = True
        validation.error = "Choose a value from the list or leave this cell blank."
        sheet.add_data_validation(validation)
        validation.add(f"{col}2:{col}1048576")
    if snapshot is not None:
        for i, row in enumerate(records, 2):
            meta = metadata.get(row[0], {})
            fields = (*values(row), row[10], row[0], *(meta.get(key) for key in extra))
            for j, value in enumerate(fields, 1):
                cell = sheet.cell(i, j, value)
                if isinstance(value, str):
                    cell.data_type = "s"
    sheet.auto_filter.ref = sheet.dimensions
    with NamedTemporaryFile(dir=path.parent, delete=False) as handle:
        temp = Path(handle.name)
    try:
        wb.save(temp)
        temp.replace(path)
    finally:
        wb.close()
        temp.unlink(missing_ok=True)


@dataclass
class PreviewRow:
    number: int
    fields: dict
    key: str = ""
    status: str = "New"
    error: str = ""


def preview_workbook(path, existing=()):
    """Keep the original stable import IDs, including occurrence within the workbook."""
    seen = set()
    ids = set()
    for row in existing:
        ids.add(row[0])
        try:
            seen.add(signature(normalize_bet(dict(zip(FIELDS, values(row))))))
        except ValueError:
            continue
    preview = []
    occurrences = Counter()
    with open(path, "rb") as source:
        wb = load_workbook(source, read_only=True, data_only=True)
        try:
            if "MATCHBET" not in wb.sheetnames:
                raise ValueError("Sheet 'MATCHBET' not found in the workbook.")
            rows = wb["MATCHBET"].iter_rows(min_row=2, max_col=10, values_only=True)
            for number, row in enumerate(rows, 2):
                if not any(value is not None and str(value).strip() for value in row):
                    continue
                raw = dict(zip(FIELDS, row))
                raw["provider"] = raw.get("provider") or "BetBy"
                try:
                    data = normalize_bet(raw)
                except ValueError as exc:
                    preview.append(PreviewRow(number, raw, status="Invalid", error=str(exc)))
                    continue
                canonical = json.dumps(data, sort_keys=True, ensure_ascii=False, allow_nan=False)
                occurrence = occurrences[canonical]
                occurrences[canonical] += 1
                digest = hashlib.sha256(f"{canonical}\n{occurrence}".encode("utf-8")).hexdigest()
                key = "import_" + digest
                status = "New"
                if key in ids:
                    status = "Already imported"
                elif occurrence or signature(data) in seen:
                    status = "Possible duplicate"
                seen.add(signature(data))
                preview.append(PreviewRow(number, data, key, status))
        finally:
            wb.close()
    return preview


def signature(data):
    return tuple(str(data[key]).casefold() for key in FIELDS)


def import_records(preview, include_duplicates=True):
    records = []
    for row in preview:
        if row.error:
            raise ValueError(f"Row {row.number}: {row.error}")
        if row.status == "Already imported":
            continue
        if row.status == "Possible duplicate" and not include_duplicates:
            continue
        records.append((row.key, row.fields))
    return records
