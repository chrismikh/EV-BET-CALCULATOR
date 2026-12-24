"""Local interface choices. Credentials are handled separately by ResultSettings."""
from PyQt6.QtCore import Qt, QSettings
from PyQt6.QtWidgets import QApplication

THEMES = ("Dark", "Light", "System")
PAGES = ("EV Calculator", "Add New Bet", "Pending Bets", "History", "Statistics")
DENSITIES = ("Comfortable", "Compact")
TIMINGS = ("Pre-match", "Live")
NORMAL_MINUTES = (30, 60, 120, 240)
FAST_MINUTES = (5, 10, 15, 30)

OPTIONS = dict(theme=THEMES, startup=PAGES, density=DENSITIES, timing=TIMINGS,
               normal_minutes=NORMAL_MINUTES, fast_minutes=FAST_MINUTES)


class Preferences:
    def __init__(self, store=None):
        self.store = store
        self.values = {}
        for key in (*OPTIONS, "sport", "bookmaker", "last_sport", "last_bookmaker"):
            value = ""
            if store is not None:
                value = store.value(key, "")
            if key in OPTIONS:
                choices = OPTIONS[key]
                value = next((v for v in choices if str(value) == str(v)), choices[0])
            self.values[key] = value

    @classmethod
    def local(cls):
        return cls(QSettings("EV Bet Calculator", "Interface"))

    def __getitem__(self, key):
        return self.values[key]

    def update(self, **changes):
        self.values.update(changes)
        if self.store is not None:
            for key, value in changes.items():
                self.store.setValue(key, value)
            self.store.sync()

    def dark(self):
        if self["theme"] == "System":
            return QApplication.styleHints().colorScheme() == Qt.ColorScheme.Dark
        return self["theme"] == "Dark"

    def apply_density(self, window):
        compact = self["density"] == "Compact"
        browser, numeric = 46, 34
        if compact:
            browser, numeric = 36, 28
        for page in (window.pending_page, window.history_page):
            page.table.verticalHeader().setDefaultSectionSize(browser)
        window.table.verticalHeader().setDefaultSectionSize(numeric)
        if window._statistics_panel_built:
            window.stats_table.verticalHeader().setDefaultSectionSize(numeric)
