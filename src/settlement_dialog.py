"""Preview manual outcomes before handing one explicit choice to the caller."""

from html import escape

from PyQt6.QtCore import Qt
from PyQt6.QtWidgets import (
    QApplication, QButtonGroup, QDialog, QHBoxLayout, QLabel, QLineEdit,
    QMessageBox, QPushButton, QVBoxLayout,
)

try:
    from src.bet_validation import calculate_profit, optional_number
    from src.utils import format_odds
except ModuleNotFoundError:
    from bet_validation import calculate_profit, optional_number
    from utils import format_odds


def _label(text):
    label = QLabel()
    label.setTextFormat(Qt.TextFormat.PlainText)
    label.setText(text)
    label.setWordWrap(True)
    return label


class _SettlementDialog(QDialog):
    def __init__(self, parent, row):
        super().__init__(parent)
        self.setWindowTitle("Settle Bet")
        self.setMinimumWidth(500)
        self.choice = None
        self.matchup = str(row[3])
        self.pick = str(row[4])
        self.odds = optional_number(row[6], 1)
        self.amount = optional_number(row[7], 0)
        self.bookmaker = str(row[11] or "Unspecified bookmaker")

        layout = QVBoxLayout(self)
        layout.setContentsMargins(22, 20, 22, 20)
        layout.setSpacing(10)
        title = _label(self.matchup)
        title.setStyleSheet("font-size: 19px; font-weight: bold;")
        layout.addWidget(title)
        layout.addWidget(_label(f"{row[1]}  ·  {row[2]}  ·  {self.bookmaker}"))
        layout.addWidget(_label(self.pick))

        terms = QHBoxLayout()
        price = "Unknown"
        if self.odds is not None:
            price = format_odds(self.odds)
        terms.addWidget(QLabel(f"Odds  {price}"))
        terms.addStretch()
        self.stake = None
        if self.amount:
            terms.addWidget(QLabel(f"Stake  €{self.amount:.2f}"))
        else:
            self.stake = QLineEdit()
            self.stake.setPlaceholderText("e.g. 10.00")
            self.stake.setAccessibleName("Stake in euros")
            self.stake.setMaximumWidth(130)
            self.stake.textChanged.connect(self._preview)
            terms.addWidget(QLabel("Stake (€)"))
            terms.addWidget(self.stake)
        layout.addLayout(terms)

        layout.addSpacing(6)
        layout.addWidget(QLabel("Choose the result"))
        self.outcomes = QButtonGroup(self)
        options = QHBoxLayout()
        for result in ("Win", "Lose", "Void"):
            button = QPushButton(result)
            button.setCheckable(True)
            self.outcomes.addButton(button)
            options.addWidget(button, 1)
        self.outcomes.buttonClicked.connect(self._preview)
        layout.addLayout(options)
        self.preview = _label("")
        layout.addWidget(self.preview)

        layout.addSpacing(12)
        actions = QHBoxLayout()
        self.delete = QPushButton("Delete Bet")
        self.delete.clicked.connect(self._ask_delete)
        negative = QApplication.instance().property("negativeColor")
        if negative:
            self.delete.setStyleSheet(f"QPushButton {{ color: {negative.name()}; background: transparent; }}")
        actions.addWidget(self.delete)
        actions.addStretch()
        cancel = QPushButton("Cancel")
        cancel.clicked.connect(self.reject)
        actions.addWidget(cancel)
        self.confirm = QPushButton("Confirm Settlement")
        self.confirm.setObjectName("PrimaryAction")
        self.confirm.setStyleSheet("""
            QPushButton:enabled {
                background: palette(highlight); color: palette(highlighted-text);
                font-weight: bold; border-color: palette(highlight);
            }
            QPushButton:enabled:hover, QPushButton:enabled:focus {
                border-color: palette(highlighted-text);
            }
        """)
        self.confirm.clicked.connect(self._settle)
        actions.addWidget(self.confirm)
        layout.addLayout(actions)
        for button in self.findChildren(QPushButton):
            button.setAutoDefault(False)
        self._preview()

    def _preview(self):
        self.confirm.setEnabled(False)
        selected = self.outcomes.checkedButton()
        if self.stake is not None:
            self.stake.setEnabled(selected is None or selected.text() != "Void")
        if selected is None:
            self.preview.setText("Select a result to see the net profit or loss.")
            return None
        result = selected.text()
        amount = self.amount
        profit = 0.0
        if result != "Void":
            if self.stake is not None:
                amount = optional_number(self.stake.text(), 0.01)
                if amount is None:
                    self.preview.setText("Enter a stake of at least €0.01 to record a win or loss.")
                    return None
                if amount != round(amount, 2):
                    self.preview.setText("Use up to two decimal places for the stake.")
                    return None
                if amount > 1_000_000:
                    self.preview.setText("Enter a stake up to €1,000,000.")
                    return None
            try:
                profit = calculate_profit(self.odds, amount, result)
            except ValueError as exc:
                self.preview.setText(str(exc))
                return None
        sign = ""
        if profit > 0:
            sign = "+"
        elif profit < 0:
            sign = "−"
        self.preview.setText(f"{result}  ·  Net profit  {sign}€{abs(profit):.2f}")
        self.confirm.setEnabled(True)
        return result, amount

    def _settle(self):
        self.choice = self._preview()
        if self.choice is not None:
            self.accept()

    def _ask_delete(self):
        reply = QMessageBox.warning(
            self, "Delete this bet?",
            f"<b>{escape(self.matchup)}</b><br>{escape(self.pick)}<br>{escape(self.bookmaker)}"
            "<br><br>Permanently delete this bet? This cannot be undone.",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No,
        )
        if reply == QMessageBox.StandardButton.Yes:
            self.choice = ("Delete", self.amount)
            self.accept()


def choose_settlement(parent, row_data):
    dialog = _SettlementDialog(parent, row_data)
    try:
        if dialog.exec() == QDialog.DialogCode.Accepted:
            return dialog.choice
        return None
    finally:
        dialog.deleteLater()
