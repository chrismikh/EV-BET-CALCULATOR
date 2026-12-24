"""Add/edit bet widgets and presentation logic for MainWindow."""

from PyQt6.QtCore import QDate, QSignalBlocker, Qt
from PyQt6.QtWidgets import (
    QCheckBox, QComboBox, QCompleter, QDateEdit, QFrame, QHBoxLayout, QLabel, QLineEdit,
    QMessageBox, QPushButton, QScrollArea, QSizePolicy, QVBoxLayout, QWidget,
)

if __package__:
    from .bet_validation import calculate_profit, optional_number
    from .normalization import name_key
else:
    from bet_validation import calculate_profit, optional_number
    from normalization import name_key


def label(text="", role=""):
    widget = QLabel(text)
    widget.setTextFormat(Qt.TextFormat.PlainText)
    widget.setObjectName(role)
    return widget


def choice(name, placeholder=None):
    combo = QComboBox()
    combo.setAccessibleName(name)
    combo.setSizeAdjustPolicy(QComboBox.SizeAdjustPolicy.AdjustToMinimumContentsLengthWithIcon)
    combo.setMinimumContentsLength(4)
    combo.setInsertPolicy(QComboBox.InsertPolicy.NoInsert)
    if placeholder:
        combo.setEditable(True)
        combo.lineEdit().setPlaceholderText(placeholder)
        completer = QCompleter(combo.model(), combo)
        completer.setCompletionMode(QCompleter.CompletionMode.PopupCompletion)
        completer.setCaseSensitivity(Qt.CaseSensitivity.CaseInsensitive)
        completer.setFilterMode(Qt.MatchFlag.MatchContains)
        combo.setCompleter(completer)
    return combo


def section(layout, number, title):
    box = QFrame()
    box.setObjectName("BetSection")
    layout.addWidget(box)
    content = QVBoxLayout(box)
    content.setContentsMargins(16, 10, 16, 12)
    content.setSpacing(9)
    header = QHBoxLayout()
    header.setSpacing(10)
    badge = label(str(number), "Step")
    badge.setFixedSize(24, 24)
    badge.setAlignment(Qt.AlignmentFlag.AlignCenter)
    header.addWidget(badge)
    header.addWidget(label(title, "SectionTitle"))
    content.addLayout(header)
    return content, header


class BetFormMixin:
    def _field(self, row, caption, widget, stretch=1):
        container = QWidget()
        container.setObjectName("BetField")
        column = QVBoxLayout(container)
        column.setContentsMargins(0, 0, 0, 0)
        column.setSpacing(4)
        title = label(caption, "Caption")
        title.setBuddy(widget)
        column.addWidget(title)
        column.addWidget(widget)
        error = label("", "Feedback")
        error.setWordWrap(True)
        error.hide()
        self._inline_errors[widget] = error
        column.addWidget(error)
        row.addWidget(container, stretch, Qt.AlignmentFlag.AlignTop)
        return title

    def _build_add_bet_panel(self, parent_layout):
        self._search_mode = False
        self._add_draft = None
        self._form_ready = False
        self._attempted_save = False
        self._invalid_fields = set()
        self._inline_errors = {}
        self.add_bet_panel = QWidget()
        self.add_bet_panel.setObjectName("BetEditor")
        panel = QVBoxLayout(self.add_bet_panel)
        panel.setContentsMargins(0, 0, 0, 0)
        panel.setSpacing(12)
        title = QHBoxLayout()
        self.add_bet_title = label("Add New Bet", "EditorTitle")
        title.addWidget(self.add_bet_title)
        title.addStretch()
        self.btn_clear_bet = QPushButton("Clear form")
        self.btn_clear_bet.setObjectName("QuietAction")
        self.btn_clear_bet.clicked.connect(self._clear_requested)
        title.addWidget(self.btn_clear_bet)
        panel.addLayout(title)

        self.bet_scroll = QScrollArea()
        self.bet_scroll.setFrameShape(QFrame.Shape.NoFrame)
        self.bet_scroll.setWidgetResizable(True)
        inner = QWidget()
        content = QVBoxLayout(inner)
        content.setContentsMargins(0, 0, 5, 0)
        content.setSpacing(12)
        self._build_match_section(content)
        self._build_pick_section(content)
        self._build_details_section(content)
        content.addStretch()
        self.bet_scroll.setWidget(inner)
        panel.addWidget(self.bet_scroll, 1)

        footer = QHBoxLayout()
        self.form_feedback = label("", "Feedback")
        self.form_feedback.setWordWrap(True)
        footer.addWidget(self.form_feedback, 1)
        self.btn_cancel_bet = QPushButton("Cancel")
        self.btn_cancel_bet.clicked.connect(self._cancel_bet)
        footer.addWidget(self.btn_cancel_bet)
        self.btn_save_another = QPushButton("Save && Add Another")
        self.btn_save_another.clicked.connect(lambda: self.save_bet(add_another=True))
        footer.addWidget(self.btn_save_another)
        self.btn_save_bet = QPushButton("Save Bet")
        self.btn_save_bet.setObjectName("PrimaryAction")
        self.btn_save_bet.setMinimumWidth(146)
        self.btn_save_bet.clicked.connect(lambda: self.save_bet())
        footer.addWidget(self.btn_save_bet)
        panel.addLayout(footer)
        parent_layout.addWidget(self.add_bet_panel, 1)
        self.add_bet_panel.hide()

        self.form_sport.currentTextChanged.connect(self._on_form_sport_changed)
        for combo in (self.form_matchup_team_a, self.form_matchup_team_b):
            combo.currentTextChanged.connect(self._sync_match_winner)
        self.form_bet.textChanged.connect(self._clear_match_winner)
        self.form_market_type.currentIndexChanged.connect(self._on_tracked_market_changed)
        for signal in (self.form_market_period.currentIndexChanged, self.form_market_line.currentTextChanged,
                       self.form_market_detail.textChanged, self.form_market_side.currentIndexChanged):
            signal.connect(self._sync_tracked_description)
        self.form_result.currentTextChanged.connect(self._render_settlement_details)
        for signal in (self.form_result.currentTextChanged, self.form_odds.textChanged,
                       self.form_bet_amount.textChanged):
            signal.connect(self._auto_calc_profit)
        for combo in (self.form_sport, self.form_tournament, self.form_provider,
                      self.form_matchup_team_a, self.form_matchup_team_b):
            combo.currentTextChanged.connect(self._check_fields)
        for edit in (self.form_odds, self.form_bet_amount, self.form_settlement_note, self.form_bet):
            edit.returnPressed.connect(self.save_bet)
        self._reset_form_to_add_mode()
        self._form_ready = True
        self._check_fields()

    def _build_match_section(self, layout):
        box, header = section(layout, 1, "Match")
        header.addStretch()
        self.btn_manual = QPushButton("Enter manually")
        self.btn_lookup = QPushButton("Find match")
        for button in (self.btn_manual, self.btn_lookup):
            button.setCheckable(True)
            header.addWidget(button)
        self.btn_manual.clicked.connect(lambda: self._set_search_mode(False))
        self.btn_lookup.clicked.connect(lambda: self._set_search_mode(True))
        self.btn_change_fixture = QPushButton("Change match")
        self.btn_change_fixture.clicked.connect(lambda: self._set_search_mode(not self._search_mode))
        self.btn_unlink_fixture = QPushButton("Unlink match")
        self.btn_unlink_fixture.clicked.connect(self._unlink_fixture)
        header.addWidget(self.btn_change_fixture)
        header.addWidget(self.btn_unlink_fixture)

        self.lbl_fixture_link = label("", "Fixture")
        self.lbl_fixture_link.setWordWrap(True)
        box.addWidget(self.lbl_fixture_link)
        row = QHBoxLayout()
        self.form_sport = choice("Sport", "Search or enter a sport")
        self._field(row, "Sport", self.form_sport)
        self.form_tournament = choice("Tournament", "Enter tournament")
        self._field(row, "Tournament", self.form_tournament)
        self.form_matchup_team_a = choice("Team A", "Team or player")
        self.form_matchup_team_b = choice("Team B", "Team or player")
        self._field(row, "Team A", self.form_matchup_team_a)
        self._field(row, "Team B (optional)", self.form_matchup_team_b)
        self.form_fixture_date = QDateEdit(QDate.currentDate())
        self.form_fixture_date.setCalendarPopup(True)
        self.form_fixture_date.setDisplayFormat("dd.MM.yyyy")
        self._field(row, "Match date (local)", self.form_fixture_date)
        self.form_fixture_query = QLineEdit()
        self.form_fixture_query.setPlaceholderText("Team or tournament")
        self.form_fixture_query.returnPressed.connect(self._search_fixture)
        self._field(row, "Search (optional)", self.form_fixture_query, 2)
        self.btn_search_fixture = QPushButton("Search matches")
        self.btn_search_fixture.clicked.connect(self._search_fixture)
        row.addWidget(self.btn_search_fixture, 0, Qt.AlignmentFlag.AlignBottom)
        box.addLayout(row)
        self.lookup_hint = label("", "Hint")
        self.lookup_hint.setWordWrap(True)
        setup = QHBoxLayout()
        setup.addWidget(self.lookup_hint, 1)
        self.btn_configure_api = QPushButton("Configure API")
        self.btn_configure_api.clicked.connect(lambda: self.open_tracking_settings())
        setup.addWidget(self.btn_configure_api)
        box.addLayout(setup)

    def _build_pick_section(self, layout):
        box, header = section(layout, 2, "Bet selection")
        self.pending_pick = label("Select a match above to see the available markets.", "Hint")
        box.addWidget(self.pending_pick)
        self.pick_controls = QWidget()
        self.pick_controls.setObjectName("BetField")
        box.addWidget(self.pick_controls)
        box = QVBoxLayout(self.pick_controls)
        box.setContentsMargins(0, 0, 0, 0)
        box.setSpacing(9)
        header.addStretch()
        self.tracking_hint = label("", "Hint")
        header.addWidget(self.tracking_hint)
        row = QHBoxLayout()
        self.form_market_type = choice("Market")
        self.form_market_type.setPlaceholderText("Choose a market")
        self._field(row, "Market", self.form_market_type, 3)
        self.form_market_period = choice("Period")
        self.form_market_period.setMinimumWidth(100)
        self.form_market_line = choice("Line")
        self.form_market_line.setMinimumWidth(142)
        self.form_market_detail = QLineEdit()
        self.form_market_detail.setMaxLength(100)
        self.form_market_side = choice("Outcome")
        self.form_bet = QLineEdit()
        self.form_bet.setPlaceholderText("Describe your bet, e.g. Over 2.5 maps")
        self.form_bet.setAccessibleName("Custom bet")
        self.pick_hint = label("", "Hint")
        self.pick_hint.setWordWrap(True)
        row.addWidget(self.pick_hint, 4)
        self.winner_controls = QWidget()
        self.winner_controls.setObjectName("BetField")
        picks = QHBoxLayout(self.winner_controls)
        picks.setContentsMargins(0, 0, 0, 0)
        self.btn_pick_team_a = QPushButton()
        self.btn_pick_team_b = QPushButton()
        self.btn_pick_draw = QPushButton("Draw")
        self._picks = {"a": self.btn_pick_team_a, "draw": self.btn_pick_draw, "b": self.btn_pick_team_b}
        for side, button in self._picks.items():
            button.setCheckable(True)
            button.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Fixed)
            button.clicked.connect(lambda checked, key=side: self._set_match_winner(key))
            picks.addWidget(button)
        self._field(row, "Winner", self.winner_controls, 5)
        self._field(row, "Your pick", self.form_bet, 5)
        self._field(row, "Outcome", self.form_market_side, 4)
        box.addLayout(row)
        extra = QHBoxLayout()
        self.period_caption = self._field(extra, "Period", self.form_market_period)
        self.line_caption = self._field(extra, "Line", self.form_market_line, 2)
        self.detail_caption = self._field(extra, "Details", self.form_market_detail, 3)
        self.market_summary = label("", "Hint")
        self.market_summary.setWordWrap(True)
        extra.addWidget(self.market_summary, 4)
        box.addLayout(extra)

    def _build_details_section(self, layout):
        box, header = section(layout, 3, "Bet details")
        header.addStretch()
        self.potential = label("", "Potential")
        header.addWidget(self.potential)
        row = QHBoxLayout()
        self.form_provider = choice("Bookmaker", "Enter bookmaker")
        self._field(row, "Bookmaker", self.form_provider, 3)
        self.form_live_status = choice("Bet timing")
        self.form_live_status.addItem("Pre-match", "NOT LIVE")
        self.form_live_status.addItem("Live", "LIVE")
        self._field(row, "Bet timing", self.form_live_status, 2)
        self.form_odds = QLineEdit()
        self.form_odds.setPlaceholderText("e.g. 1.75")
        self._field(row, "Decimal odds", self.form_odds, 2)
        self.form_bet_amount = QLineEdit()
        self.form_bet_amount.setPlaceholderText("e.g. 10.00")
        self.amount_caption = self._field(row, "Stake (€)", self.form_bet_amount, 2)
        box.addLayout(row)
        settlement = QHBoxLayout()
        self.already_settled = QCheckBox("Already settled")
        self.already_settled.setStyleSheet("background: transparent;")
        self.already_settled.toggled.connect(self._toggle_already_settled)
        settlement.addWidget(self.already_settled)
        self.form_result = choice("Result")
        self.form_result.addItems(["(Pending)", "Win", "Lose", "Void"])
        self.form_result.setPlaceholderText("Choose result")
        self.form_result.setMinimumWidth(145)
        self.result_caption = label("Result", "Caption")
        self.result_caption.setBuddy(self.form_result)
        settlement.addWidget(self.result_caption)
        settlement.addWidget(self.form_result)
        self.result_hint = label("Settle later in Pending Bets.", "Hint")
        settlement.addWidget(self.result_hint, 1)
        self.form_settlement_note = QLineEdit()
        self.form_settlement_note.setPlaceholderText("Settlement note (optional)")
        self.form_settlement_note.setAccessibleName("Settlement note")
        settlement.addWidget(self.form_settlement_note, 2)
        box.addLayout(settlement)
        result_error = label("", "Feedback")
        result_error.hide()
        self._inline_errors[self.form_result] = result_error
        box.addWidget(result_error)
        self.form_profit = label("", "Potential")
        header.addWidget(self.form_profit)
        self.lbl_settlement_source = label("", "Hint")
        self.lbl_settlement_source.setWordWrap(True)
        box.addWidget(self.lbl_settlement_source)

    def _toggle_already_settled(self, checked):
        # A recorded result must always be an explicit choice.
        index = 0
        if checked:
            index = -1
        self.form_result.setCurrentIndex(index)
        if checked:
            self.form_result.setFocus()
            self.bet_scroll.ensureWidgetVisible(self.form_result)

    def _sync_entry_actions(self):
        editing = self.editing_bet_id is not None
        settled = self.form_result.currentIndex() != 0
        self.btn_save_another.setVisible(not editing)
        self.already_settled.setVisible(not editing)
        with QSignalBlocker(self.already_settled):
            self.already_settled.setChecked(settled)
        self.result_caption.setVisible(editing)
        self.form_result.setVisible(editing or settled)

    def _set_search_mode(self, enabled):
        self._search_mode = enabled
        self._show_match_controls()
        self._check_fields()

    def _show_match_controls(self):
        linked = self._linked_fixture is not None
        search = self._search_mode
        manual = not linked and not search
        ready = search and bool(self.result_settings.keys())
        self.btn_manual.setChecked(manual)
        self.btn_lookup.setChecked(search)
        self.btn_manual.setVisible(not linked)
        self.btn_lookup.setVisible(not linked)
        self.btn_change_fixture.setVisible(linked)
        self.btn_change_fixture.setText("Change match")
        if search:
            self.btn_change_fixture.setText("Cancel search")
        self.btn_unlink_fixture.setVisible(linked)
        self.lbl_fixture_link.setVisible(linked)
        self.form_sport.parentWidget().setVisible(manual or (ready and not linked))
        for widget in (self.form_tournament, self.form_matchup_team_a, self.form_matchup_team_b):
            widget.parentWidget().setVisible(manual)
        for widget in (self.form_fixture_date, self.form_fixture_query):
            widget.parentWidget().setVisible(ready)
        self.btn_search_fixture.setVisible(ready)
        self.lookup_hint.setVisible(search)
        self.btn_configure_api.setVisible(search and not ready)
        if not ready:
            self.lookup_hint.setText("Add an API key in Settings to find matches, or enter the match manually.")
        elif linked:
            self.lookup_hint.setText("Choosing a replacement clears your pick. Unlink to change sport.")
        elif self.form_bet.text():
            self.lookup_hint.setText("Choosing a match replaces the manual match and clears your pick.")
        else:
            self.lookup_hint.setText("Choose a sport and search by the match date in your local time zone.")
        self.pick_controls.setVisible(manual or linked)
        self.tracking_hint.setVisible(manual or linked)
        self.pending_pick.setVisible(search and not linked)

    def _custom_selected(self):
        return self.form_market_type.currentText() == "Custom bet"

    def _show_pick_controls(self):
        market = self.form_market_type.currentData()
        linked = self._linked_fixture is not None
        custom = self._custom_selected()
        winner = not custom and market in (None, "match_winner", "match_1x2")
        self.form_bet.setVisible(custom)
        if winner or custom:
            self.form_market_side.hide()
        self.tracking_hint.setText("Manual settlement")
        if linked and not custom:
            self.tracking_hint.setText("Linked for result checks")
        selected = self._match_winner_side
        if linked:
            selected = self.form_market_side.currentData()
        teams = {"a": self.form_matchup_team_a.currentText().strip(),
                 "b": self.form_matchup_team_b.currentText().strip()}
        no_teams = winner and not any(teams.values())
        self.pick_hint.setVisible(no_teams)
        self.pick_hint.setText("Enter the teams above to choose a winner.")
        self.winner_controls.parentWidget().setVisible(winner and not no_teams)
        for control in (self.form_bet, self.form_market_side, self.form_market_period,
                        self.form_market_line, self.form_market_detail):
            control.parentWidget().setVisible(not control.isHidden())
        if not self.form_market_period.isHidden():
            self.period_caption.setText(self.form_market_period.itemText(0).rsplit(" ", 1)[0])
        if not self.form_market_line.isHidden():
            self.line_caption.setText(self.form_market_line.itemText(0).removeprefix("Select ").capitalize())
        if not self.form_market_detail.isHidden():
            self.detail_caption.setText(self.form_market_detail.placeholderText())
        for side, button in self._picks.items():
            if side == "draw":
                visible = winner and market == "match_1x2"
            else:
                visible = winner and bool(teams[side])
                text = teams[side] + " wins"
                button.setText(text.replace("&", "&&"))
                button.setToolTip(text)
            button.setVisible(visible)
            button.setEnabled(visible)
            button.setChecked(visible and selected == side)
        self.market_summary.setVisible(bool(market) and not winner)
        self.market_summary.setText(self.form_bet.text() or "Complete your selection to see the bet.")
        if market:
            self.form_market_type.setToolTip(self.form_market_type.currentText())
        else:
            self.form_market_type.setToolTip("")
        self._check_fields()

    def _auto_calc_profit(self, *args):
        result = self.form_result.currentText()
        odds = self.form_odds.text()
        amount = self.form_bet_amount.text()
        self.form_profit.clear()
        self.potential.clear()
        try:
            profit = calculate_profit(odds, amount, "Win")
            if result == "(Pending)":
                payout = float(odds.replace(",", ".")) * float(amount.replace(",", "."))
                self.potential.setText(f"Potential return  €{payout:.2f}      Profit  +€{profit:.2f}")
            elif result:
                self.form_profit.setText(f"Profit  €{calculate_profit(odds, amount, result):.2f}")
        except ValueError:
            pass
        self._check_fields()

    def _field_errors(self):
        errors = {}
        linked = self._linked_fixture is not None
        if self._search_mode:
            if linked:
                errors[self.btn_change_fixture] = "Choose a replacement match or cancel the search."
            elif not self.result_settings.keys():
                errors[self.btn_manual] = "Enter the match manually or set up a result API."
            elif not self.form_sport.currentText().strip():
                errors[self.form_sport] = "Choose a sport first."
            else:
                errors[self.btn_search_fixture] = "Find and select a match first."
        if not linked and not self._search_mode:
            if not self.form_sport.currentText().strip():
                errors[self.form_sport] = "Choose a sport."
            if not self.form_tournament.currentText().strip():
                errors[self.form_tournament] = "Enter a tournament."
            a = self.form_matchup_team_a.currentText().strip()
            b = self.form_matchup_team_b.currentText().strip()
            if not (a or b):
                errors[self.form_matchup_team_a] = "Enter a team or player."
            elif a and name_key(a) == name_key(b):
                errors[self.form_matchup_team_b] = "Choose two different teams."
        if not self.form_bet.text().strip() and not self._search_mode:
            if self._custom_selected():
                errors[self.form_bet] = "Describe your custom bet."
            elif not self.form_market_side.isHidden() and self.form_market_side.currentData() is None:
                errors[self.form_market_side] = "Choose an outcome."
            elif not self.form_market_line.isHidden() and self._market_values()[3] is None:
                errors[self.form_market_line] = "Choose a valid line."
            elif not self.form_market_detail.isHidden() and not self.form_market_detail.text().strip():
                errors[self.form_market_detail] = self.form_market_detail.placeholderText()
            elif not self.form_market_line.isHidden():
                errors[self.form_market_line] = "Check the selected line."
            elif not self.form_market_detail.isHidden():
                errors[self.form_market_detail] = "Check the selection format. " + self.form_market_detail.placeholderText()
            elif self.form_matchup_team_a not in errors:
                errors[self.form_market_type] = "Choose a winner or select another market."
        if not self.form_provider.currentText().strip():
            errors[self.form_provider] = "Choose a bookmaker."
        if optional_number(self.form_odds.text(), 1) is None:
            errors[self.form_odds] = "Enter odds of at least 1.00."
        amount = self.form_bet_amount.text()
        if amount and optional_number(amount, 0) is None:
            errors[self.form_bet_amount] = "Enter a stake of zero or more."
        elif not amount and self.form_result.currentText() in ("Win", "Lose"):
            old = self._editing_original
            if (not old or old[8] != self.form_result.currentText() or optional_number(old[7]) is not None
                    or optional_number(old[6]) != optional_number(self.form_odds.text())):
                errors[self.form_bet_amount] = "Enter the stake for a win or loss."
        if self.form_result.currentIndex() == -1:
            errors[self.form_result] = "Choose a result."
        return errors

    def _check_fields(self, *args):
        if not self._form_ready:
            return
        errors = self._field_errors()
        marked = set(errors)
        if not self._attempted_save:
            marked = {w for w in errors if w in (self.form_odds, self.form_bet_amount) and w.text()}
            if self.form_matchup_team_b in errors:
                marked.add(self.form_matchup_team_b)
        for widget in self._invalid_fields ^ marked:
            widget.setProperty("invalid", widget in marked)
            widget.style().unpolish(widget)
            widget.style().polish(widget)
            widget.update()
        for widget in self._invalid_fields | marked:
            message = ""
            if widget in marked:
                message = errors[widget]
            widget.setAccessibleDescription(message)
            if widget in self._inline_errors:
                error = self._inline_errors[widget]
                error.setText(message)
                error.setVisible(bool(message))
        self._invalid_fields = marked
        message = next((msg for w, msg in errors.items() if w in marked and w not in self._inline_errors), "")
        if not message and self._attempted_save and marked:
            message = "Check the highlighted fields before saving."
        self.form_feedback.setText(message)

    def _validate_entry(self):
        self._attempted_save = True
        self._check_fields()
        errors = self._field_errors()
        if not errors:
            return True
        first = next(iter(errors))
        first.setFocus()
        self.bet_scroll.ensureWidgetVisible(first)
        return False

    def _entry_state(self):
        return dict(
            fixture=self._linked_fixture, search=self._search_mode, date=self.form_fixture_date.date(),
            query=self.form_fixture_query.text(), sport=self.form_sport.currentText(),
            tournament=self.form_tournament.currentText(), a=self.form_matchup_team_a.currentText(),
            b=self.form_matchup_team_b.currentText(), market=self.form_market_type.currentIndex(),
            period=self.form_market_period.currentIndex(), line=self.form_market_line.currentText(),
            side=self.form_market_side.currentIndex(), detail=self.form_market_detail.text(),
            winner=self._match_winner_side, bet=self.form_bet.text(), provider=self.form_provider.currentText(),
            timing=self.form_live_status.currentIndex(), odds=self.form_odds.text(),
            stake=self.form_bet_amount.text(), result=self.form_result.currentIndex(),
            note=self.form_settlement_note.text())

    def _restore_add_draft(self):
        state = self._add_draft
        self._add_draft = None
        if not state:
            return
        if state["fixture"]:
            self._select_fixture(state["fixture"])
        else:
            self.form_sport.setCurrentText(state["sport"])
            self.form_tournament.setCurrentText(state["tournament"])
            self.form_matchup_team_a.setCurrentText(state["a"])
            self.form_matchup_team_b.setCurrentText(state["b"])
        self.form_fixture_date.setDate(state["date"])
        self.form_fixture_query.setText(state["query"])
        self.form_market_type.setCurrentIndex(state["market"])
        self.form_market_period.setCurrentIndex(state["period"])
        self.form_market_line.setCurrentText(state["line"])
        self.form_market_detail.setText(state["detail"])
        self.form_market_side.setCurrentIndex(state["side"])
        if state["winner"]:
            self._set_match_winner(state["winner"])
        elif self._custom_selected():
            self.form_bet.setText(state["bet"])
        self.form_provider.setCurrentText(state["provider"])
        self.form_live_status.setCurrentIndex(state["timing"])
        self.form_odds.setText(state["odds"])
        self.form_bet_amount.setText(state["stake"])
        self.form_result.setCurrentIndex(state["result"])
        self.form_settlement_note.setText(state["note"])
        self._set_search_mode(state["search"])

    def _confirm_discard(self):
        if self._entry_state() == self._initial_entry:
            return True
        return QMessageBox.question(
            self, "Discard changes?", "Discard the unsaved changes to this bet?",
            QMessageBox.StandardButton.Discard | QMessageBox.StandardButton.Cancel,
            QMessageBox.StandardButton.Cancel) == QMessageBox.StandardButton.Discard

    def _clear_requested(self):
        if self._confirm_discard():
            self.clear_bet_form()

    def _cancel_bet(self):
        if not self._confirm_discard():
            return
        editing = self.editing_bet_id is not None
        self._reset_form_to_add_mode()
        if editing:
            self._return_to_bets(self.editing_bet_source_tab)
        else:
            self.show_data_table_panel()
