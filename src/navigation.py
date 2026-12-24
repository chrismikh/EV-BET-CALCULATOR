"""Stable navigation and page-level controls for the desktop window."""
from PyQt6.QtCore import QSize, Qt
from PyQt6.QtGui import QIcon, QPixmap
from PyQt6.QtWidgets import (
    QComboBox, QFrame, QGridLayout, QHBoxLayout, QLabel,
    QPushButton, QSizePolicy, QVBoxLayout, QWidget,
)

# Simple line icons drawn in the current theme's text colour.
_PATHS = {
    "add": "M12 5v14M5 12h14",
    "calculator": "M5 3h14v18H5z M8 7h8 M8 11h1m3 0h1m3 0h.1 M8 15h1m3 0h1m3 0h.1 M8 18h1m3 0h1m3 0h.1",
    "pending": "M21 12a9 9 0 1 1-18 0 9 9 0 1 1 18 0 M12 7v5l4 2",
    "history": "M3 11a9 9 0 1 1 2 7 M3 5v6h6 M12 7v5l3 2",
    "statistics": "M4 20V4m0 16h17 M9 16v-4m5 4V6m5 10V9",
    "settings": "M4 6h7m4 0h5M4 12h2m4 0h10M4 18h10m4 0h2 M15 6a2 2 0 1 1-4 0 2 2 0 1 1 4 0 M10 12a2 2 0 1 1-4 0 2 2 0 1 1 4 0 M18 18a2 2 0 1 1-4 0 2 2 0 1 1 4 0",
    "refresh": "M4 11a8 8 0 0 1 14-4l2 3m0-6v6h-6 M20 13a8 8 0 0 1-14 4l-2-3m0 6v-6h6",
}


def nav_icon(key, color):
    svg = f"""<svg xmlns="http://www.w3.org/2000/svg" width="40" height="40" viewBox="0 0 24 24">
    <path d="{_PATHS[key]}" stroke="{color}" stroke-width="1.8" stroke-linecap="round"
          stroke-linejoin="round" fill="none"/></svg>"""
    image = QPixmap()
    image.loadFromData(svg.encode(), "SVG")
    return QIcon(image)


def caption(text, role="Muted"):
    label = QLabel(text)
    label.setObjectName(role)
    return label


def combo(name):
    widget = QComboBox()
    widget.setAccessibleName(name)
    widget.setSizeAdjustPolicy(QComboBox.SizeAdjustPolicy.AdjustToMinimumContentsLengthWithIcon)
    widget.setSizePolicy(QSizePolicy.Policy.Preferred, QSizePolicy.Policy.Fixed)
    widget.setMinimumWidth(80)
    widget.currentTextChanged.connect(widget.setToolTip)
    return widget


class NavigationMixin:
    def _build_sidebar(self, root):
        self.sidebar = QWidget()
        self.sidebar.setObjectName("Sidebar")
        self.sidebar.setFixedWidth(212)
        root.addWidget(self.sidebar)
        layout = QVBoxLayout(self.sidebar)
        layout.setContentsMargins(14, 22, 14, 16)
        layout.setSpacing(6)
        layout.addWidget(caption("EV Bet Calculator", "Brand"))
        layout.addSpacing(15)
        self._icon_buttons = {}
        self._nav_buttons = []

        def button(key, title, action, page=True):
            btn = QPushButton(title)
            btn.setObjectName("NavItem")
            btn.setCheckable(page)
            btn.setIconSize(QSize(19, 19))
            btn.setMinimumHeight(40)
            btn.clicked.connect(action)
            layout.addWidget(btn)
            self._icon_buttons[key] = btn
            if page:
                self._nav_buttons.append(btn)
            return btn

        self.btn_add_bet = button("add", "Add New Bet", self.show_add_bet_panel)
        self.btn_add_bet.setObjectName("NewBet")
        layout.addSpacing(12)
        self.btn_data_table = button("calculator", "EV Calculator", self.show_data_table_panel)
        self.btn_pending_bets = button("pending", "Pending Bets (0)", self.show_pending_bets_panel)
        self.btn_history = button("history", "History", self.show_history_panel)
        self.btn_statistics = button("statistics", "Statistics", self.show_statistics_panel)
        layout.addStretch()
        self.btn_settings = button("settings", "Settings", self.open_settings_dialog, False)
        line = QFrame()
        line.setObjectName("Divider")
        line.setFixedHeight(1)
        layout.addWidget(line)
        self.btn_refresh = button("refresh", "Refresh data", lambda: self.refresh_data(True, True), False)
        self.last_sync = caption("Not synced yet")
        self.last_sync.setAlignment(Qt.AlignmentFlag.AlignCenter)
        layout.addWidget(self.last_sync)
        self._refresh_icons()

    def _refresh_icons(self):
        normal, primary = "#34445e", "#ffffff"
        if self.dark_mode:
            normal, primary = "#d3d9ee", "#162035"
        for key, btn in self._icon_buttons.items():
            color = normal
            if key == "add":
                color = primary
            btn.setIcon(nav_icon(key, color))

    def _build_calculator_controls(self, layout):
        self.history_controls = QWidget()
        filters = QGridLayout(self.history_controls)
        filters.setContentsMargins(0, 0, 0, 0)
        filters.setHorizontalSpacing(10)
        filters.setVerticalSpacing(6)
        title = QHBoxLayout()
        title.setSpacing(8)
        title.addWidget(caption("EV Calculator", "PageTitle"))
        title.addStretch()
        method = QPushButton("How EV works")
        method.clicked.connect(self._explain_ev)
        title.addWidget(method)
        clear = QPushButton("Clear odds")
        clear.clicked.connect(self._clear_odds)
        title.addWidget(clear)
        reset = QPushButton("Reset filters")
        reset.clicked.connect(self._reset_calculator_filters)
        title.addWidget(reset)
        filters.addLayout(title, 0, 0, 1, 5)
        self.sport_combo = combo("Sport")
        self.bettype_combo = combo("Bet timing")
        self.bettype_combo.addItems(["Live", "Pre-match"])
        self.team_combo = combo("Team")
        self.team_combo.addItem("All Teams")
        self.tournament_combo = combo("Tournament")
        self.tournament_combo.addItem("All Tournaments")
        self.provider_combo = combo("Bookmaker")
        self.provider_combo.addItem("All Bookmakers")
        for col, (name, widget, weight) in enumerate((
            ("Sport", self.sport_combo, 3), ("Bet timing", self.bettype_combo, 3),
            ("Team", self.team_combo, 4), ("Tournament", self.tournament_combo, 5),
            ("Bookmaker", self.provider_combo, 4),
        )):
            filters.addWidget(caption(name), 1, col)
            filters.addWidget(widget, 2, col)
            filters.setColumnStretch(col, weight)
        layout.addWidget(self.history_controls)

    def _reset_calculator_filters(self):
        for field in (self.sport_combo, self.bettype_combo, self.team_combo,
                      self.tournament_combo, self.provider_combo, self.minimum_sample):
            if field.count():
                field.setCurrentIndex(0)
