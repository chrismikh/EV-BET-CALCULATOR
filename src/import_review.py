"""Confirm the exact normalized records that will be passed to the importer."""
from PyQt6.QtCore import Qt, QAbstractTableModel, QModelIndex
from PyQt6.QtWidgets import (
    QCheckBox, QComboBox, QDialog, QHBoxLayout, QLabel, QPushButton, QTableView, QVBoxLayout,
)

try:
    from src.workbook import FIELDS, HEADERS, import_records
except ModuleNotFoundError:
    from workbook import FIELDS, HEADERS, import_records


class PreviewModel(QAbstractTableModel):
    headers = ("Row", "Review", *HEADERS)

    def __init__(self, preview):
        super().__init__()
        self.preview = preview
        self.rows = preview

    def filter_rows(self, status):
        self.beginResetModel()
        self.rows = self.preview
        if status != "All rows":
            self.rows = [row for row in self.preview if row.status == status]
        self.endResetModel()

    def rowCount(self, parent=QModelIndex()):
        if parent.isValid():
            return 0
        return len(self.rows)

    def columnCount(self, parent=QModelIndex()):
        if parent.isValid():
            return 0
        return len(self.headers)

    def headerData(self, section, orientation, role):
        if role == Qt.ItemDataRole.DisplayRole and orientation == Qt.Orientation.Horizontal:
            return self.headers[section]

    def data(self, index, role):
        if not index.isValid() or role not in (Qt.ItemDataRole.DisplayRole, Qt.ItemDataRole.ToolTipRole):
            return None
        row = self.rows[index.row()]
        col = index.column()
        if col == 0:
            return str(row.number)
        if col == 1:
            return row.error or row.status
        value = row.fields.get(FIELDS[col - 2])
        if value is None:
            return ""
        return str(value)


class ImportReview(QDialog):
    def __init__(self, parent, preview):
        super().__init__(parent)
        self.setWindowTitle("Review Excel import")
        self.resize(990, 540)
        self.preview = preview
        self.model = PreviewModel(preview)
        layout = QVBoxLayout(self)
        layout.setContentsMargins(18, 18, 18, 18)
        layout.setSpacing(12)
        top = QHBoxLayout()
        title = QLabel(f"Review {len(preview):,} rows")
        title.setObjectName("PageTitle")
        top.addWidget(title)
        top.addStretch()
        self.filter = QComboBox()
        self.filter.setAccessibleName("Show rows by validation status")
        self.filter.addItem("All rows")
        statuses = [r.status for r in preview]
        for status in ("Invalid", "Possible duplicate", "Already imported", "New"):
            if status in statuses:
                self.filter.addItem(status)
        self.filter.currentTextChanged.connect(self.model.filter_rows)
        top.addWidget(self.filter)
        layout.addLayout(top)
        counts = (f'{statuses.count("New"):,} new   ·   Possible duplicates  {statuses.count("Possible duplicate"):,}'
                  f'   ·   Already imported  {statuses.count("Already imported"):,}   ·   Invalid  {statuses.count("Invalid"):,}')
        layout.addWidget(QLabel(counts))
        table = QTableView()
        table.setModel(self.model)
        table.setAlternatingRowColors(True)
        table.verticalHeader().hide()
        table.setSelectionBehavior(QTableView.SelectionBehavior.SelectRows)
        table.setShowGrid(False)
        for i, size in enumerate((60, 260, 100, 150, 200, 200, 120, 80, 120, 85, 100, 125)):
            table.setColumnWidth(i, size)
        layout.addWidget(table, 1)
        details = QLabel()
        details.setTextFormat(Qt.TextFormat.PlainText)
        details.setWordWrap(True)
        details.setObjectName("Muted")
        layout.addWidget(details)

        def show_details(index):
            if not index.isValid():
                details.clear()
                return
            row = self.model.rows[index.row()]
            fields = row.fields
            reason = row.error
            if not reason:
                reason = (f'{fields["matchup"]}   ·   {fields["bet"]}   ·   {fields["odds"]:g} odds'
                          f'   ·   €{fields["bet_amount"]:.2f} stake   ·   {fields["result"] or "Pending"}'
                          f'   ·   {fields["provider"]}')
            details.setText(f"Row {row.number}   ·   {reason}")

        table.selectionModel().currentChanged.connect(show_details)
        self.filter.currentTextChanged.connect(lambda: table.selectRow(0))
        table.selectRow(0)
        self.include = QCheckBox("Include possible duplicates as separate bets")
        self.include.setVisible("Possible duplicate" in statuses and "Invalid" not in statuses)
        self.include.toggled.connect(self.update_count)
        layout.addWidget(self.include)
        self.note = QLabel()
        self.note.setWordWrap(True)
        layout.addWidget(self.note)
        actions = QHBoxLayout()
        actions.addStretch()
        cancel = QPushButton("Cancel")
        cancel.clicked.connect(self.reject)
        actions.addWidget(cancel)
        self.confirm = QPushButton()
        self.confirm.setObjectName("PrimaryAction")
        self.confirm.clicked.connect(self.accept)
        self.confirm.setAutoDefault(False)
        actions.addWidget(self.confirm)
        layout.addLayout(actions)
        self.records = []
        if "Invalid" in statuses:
            self.filter.setCurrentText("Invalid")
            self.note.setText("Correct the invalid rows in Excel and preview again. No bets have been imported.")
            self.confirm.setText("Import blocked")
            self.confirm.setEnabled(False)
        else:
            self.update_count()

    def update_count(self):
        self.records = import_records(self.preview, self.include.isChecked())
        pending = sum(not data["result"] for _, data in self.records)
        count = len(self.records)
        self.note.setText(f"Importing {count - pending} settled and {pending} pending across all rows. "
                          "Previously imported IDs are always skipped. Existing bets stay unchanged.")
        self.confirm.setText(f"Confirm import ({count:,})")
        self.confirm.setEnabled(bool(self.records))
