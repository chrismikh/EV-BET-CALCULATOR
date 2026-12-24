"""Read-only detail panel shared by pending bets and history."""

from datetime import datetime

from PyQt6.QtCore import Qt
from PyQt6.QtWidgets import QGridLayout, QLabel, QSizePolicy, QWidget

try:
    from src.bet_validation import optional_number
    from src.utils import format_odds
except ModuleNotFoundError:
    from bet_validation import optional_number
    from utils import format_odds


def format_local_date(value):
    """Convert aware timestamps to local time and keep legacy times as entered."""
    if not value:
        return "—"
    try:
        stamp = datetime.fromisoformat(str(value).replace("Z", "+00:00"))
        if stamp.utcoffset() is not None:
            stamp = stamp.astimezone()
        return stamp.strftime("%d.%m.%Y %H:%M")
    except (ValueError, OverflowError, OSError):
        return str(value)


def format_money(value, signed=False):
    amount = optional_number(value)
    if amount is None:
        return "—"
    sign = ""
    if amount < 0:
        sign = "−"
    elif signed and amount > 0:
        sign = "+"
    return f"{sign}€{abs(amount):.2f}"


class BetDetails(QWidget):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setObjectName("BetDetails")
        self.setAttribute(Qt.WidgetAttribute.WA_StyledBackground)
        self.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Preferred)
        self.setStyleSheet("""
            QWidget#BetDetails { background: palette(alternate-base); border-radius: 9px; }
            #BetDetails QLabel { background: transparent; border: none; padding: 0; }
            #BetDetails QLabel[heading="true"] { font-weight: 600; font-size: 14px; }
        """)
        grid = QGridLayout(self)
        grid.setContentsMargins(14, 10, 14, 10)
        grid.setHorizontalSpacing(16)
        grid.setVerticalSpacing(4)
        for column, stretch in enumerate((36, 34, 30)):
            grid.setColumnStretch(column, stretch)

        def field(row, column, span=1):
            label = QLabel()
            label.setTextFormat(Qt.TextFormat.PlainText)
            label.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
            label.setWordWrap(True)
            # A single long imported token must not widen the surrounding table.
            label.setMinimumWidth(1)
            label.setAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignTop)
            label.setProperty("heading", row == 0)
            grid.addWidget(label, row, column, 1, span)
            return label

        self.match = field(0, 0)
        self.pick = field(0, 1)
        self.result = field(0, 2)
        self.competition = field(1, 0)
        self.price = field(1, 1)
        self.tracking = field(1, 2)
        self.bookmaker = field(2, 0)
        self.recorded = field(2, 1)
        self.start = field(2, 2)
        self.note = field(3, 0, 3)

    def set_bet(self, row, metadata, review=None):
        metadata = metadata or {}
        _, sport, tournament, match, pick, timing, odds, stake, result, profit, recorded, book = row
        self.match.setText(str(match or "Unknown match"))
        self.pick.setText(str(pick or "Unknown selection"))
        self.competition.setText(" · ".join(filter(None, (sport, tournament))))
        timing = {"LIVE": "Live", "NOT LIVE": "Pre-match"}.get(str(timing).upper(), timing)
        self.bookmaker.setText(" · ".join(filter(None, (book or "Unknown bookmaker", timing))))
        price = optional_number(odds, 1)
        odds_text = "—"
        if price is not None:
            odds_text = format_odds(price)
        self.price.setText(f"Odds {odds_text}   ·   Stake {format_money(stake)}")
        self.recorded.setText(f"Recorded {format_local_date(recorded)}")
        start = metadata.get("scheduled_start")
        self.start.setVisible(bool(start))
        if start:
            self.start.setText(f"Start {format_local_date(start)} (local)")
        else:
            self.start.clear()

        provider = metadata.get("api_provider")
        provider = {"cito": "Cito", "api_sports": "API-Sports", "oddspapi": "OddsPapi"}.get(provider, provider)
        note = ""
        if result:
            self.result.setText(f"{result}   ·   Profit {format_money(profit, signed=True)}")
            source = metadata.get("settlement_source")
            tracking = "Settlement source unknown"
            if source == "manual":
                tracking = "Manually settled"
            elif source == "api_reviewed":
                tracking = f"Reviewed {provider or 'API'} result"
            if metadata.get("settled_at"):
                tracking += f" · {format_local_date(metadata['settled_at'])}"
            if metadata.get("settlement_note"):
                note = f"Settlement note · {metadata['settlement_note']}"
        else:
            self.result.setText("Pending")
            tracking = "Manual tracking"
            if metadata.get("fixture_id"):
                tracking = f"Linked to {provider or 'results API'}"
                if not metadata.get("market_type"):
                    tracking += " · Manual settlement"
            if review and review.bet_id == row[0]:
                tracking = f"{tracking} · {review.status}"
                if review.result:
                    self.result.setText(f"Pending   ·   Suggested {review.result}")
                if review.note:
                    note = f"Result check · {review.note}"
        self.tracking.setText(tracking)
        self.note.setText(note)
        self.note.setVisible(bool(note))
