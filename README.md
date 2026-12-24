# EV Bet Calculator

A Python desktop application for tracking and analyzing sports & esports bets. Uses a Firebase Firestore backend via the REST API to store all bet data and calculates **Expected Value (EV)** using Bayesian shrinkage to help decide which odds are worth betting on. Authentication is handled seamlessly via Google OAuth.

## Features

- **Firebase Firestore Database** — all bet data is stored in the cloud and synced securely using Google OAuth authentication.
- **Add & manage bets** — searchable suggestions from saved bets, spelling confirmation, match-winner shortcuts, and custom selections
- **Pending Bets** - a searchable list or cards, linked fixture checks, reviewable result proposals and confirmed manual settlement
- **History** - a separate page with filters, settlement details and Excel or CSV export
- **EV Calculator** - compare two prices side by side with break-even, historical and adjusted win rates, estimated EV and sample sizes
- **Statistics** - cumulative profit, settled ROI, win rate, drawdown and seven interactive performance breakdowns
- **Import & Export** — Excel templates, import previews, duplicate checks and full bet exports
- **General settings** — Dark, Light or System theme, table density, startup page and bet defaults
- **Data Management** — export all bets and review the count before permanent deletion

## Requirements

- Python 3.10+
- A Google Cloud / Firebase project with Firestore and Google Sign-In enabled.
- Provide your `client_secrets.json` containing the Client ID from Google OAuth inside the `src` directory (with `firebase_api_key` and `project_id` custom fields or set as environment variables).
- Dependencies listed in `requirements.txt`

## Windows executable

Download `ev-bet-calculator.exe` and the setup files from [GitHub Releases](https://github.com/chrismikh/EV-BET-CALCULATOR/releases). Python is not required to run the executable.

Place your `client_secrets.json` beside the executable. [client_secrets.example.json](client_secrets.example.json) shows the required Desktop OAuth and Firebase configuration fields. The release includes placeholders only; it does not include your configuration or saved login tokens. Packaged logins persist in `%LOCALAPPDATA%\EV Bet Calculator\token.json` rather than the executable's temporary extraction folder.

To build on Windows:

```powershell
python -m pip install -r requirements-build.txt
python -B -m unittest discover -s tests -v
python scripts/build_windows.py
.\dist\ev-bet-calculator.exe --smoke-test .\build\exe-smoke-test.json
```

The build generates a single executable, setup instructions, an example configuration, dependency versions, and SHA-256 checksums in `dist/`. No signing certificate is configured, so the executable is unsigned.

## Installation

```bash
# Clone the repository
git clone <repo-url>
cd "EV BET calculator"

# Create a virtual environment (recommended)
python -m venv venv
venv\Scripts\activate   # Windows
# source venv/bin/activate  # macOS / Linux

# Install dependencies
pip install -r requirements.txt
```

## Usage

Ensure you have your `client_secrets.json` file inside the `src/` folder.
Run the application:

```bash
python src/main.py
```

On first launch, it will open your default browser to authenticate your Google Account.
Authentication, refreshes, saves, imports, and resets run in the background. A failed refresh preserves the last loaded data. Network requests have connection/read timeouts; browser sign-in allows two minutes.

## Settings and Excel workbooks

In **Settings → General**, choose a theme, startup page, table density and defaults for new bets. Leave sport or bookmaker blank to reuse the value from the last new bet saved on this device. These preferences stay local. Editing a saved record does not change the remembered values.

In **Settings → Import & Export**, choose **Save template** for a blank workbook or select an existing `.xlsx` file. The **MATCHBET** sheet must have its headers on the first row and use this column order.

| A | B | C | D | E | F | G | H | I |
|---|---|---|---|---|---|---|---|---|
| Sport | Tournament | Matchup | Bet | Live Status | Odds | Bet Amount (€) | Result | Profit |

Column J may contain a Provider; it defaults to `BetBy` when omitted. Decimal odds must be finite and at least 1, and stakes must be finite and nonnegative. Results may be `Win`, `Lose`, `Void`, or blank for pending bets. Missing win/loss profit is calculated from odds and stake. Pending and void profit is zero.

Select **Preview import**. Filter the preview by status to inspect issues. Fix invalid rows in the source workbook and preview again. Empty rows are ignored. The app skips previously imported IDs and flags repeated rows or matches to loaded bets as possible duplicates. Check **Include possible duplicates as separate bets** only if you intend to add those rows. The confirmation count includes all selected rows across preview filters.

Only the previewed records are written, in batches of up to 100. If a batch fails, earlier batches remain saved. Retrying an unchanged workbook skips their IDs and preserves subsequent manual edits. Changed rows can create new bets.

**Export database** writes pending and settled bets to Excel. Columns after J contain the original timestamps, record IDs and available tracking or settlement details for reference. Import reads only A–J and assigns new dates to inserted bets. Keep the export for your records. Reimporting it cannot restore original IDs or fixture links.

In **Data Management**, export a copy before clearing your database. Permanent deletion requires typing `DELETE` and confirming the loaded bet count. If the records have changed since they were loaded, review the refreshed data before trying again.

## Adding a bet

1. Open **Add New Bet**. Enter the sport, tournament and participants, or choose **Find match** to link a fixture. Typing in the manual fields searches saved names.
2. Select the winner by name, choose a market for a linked match or use **Custom bet** for free text. Choosing a replacement fixture clears the previous pick.
3. Enter the bookmaker, timing and decimal odds. New entries default to **Pre-match**. Enter a stake in euros to see the potential return including stake and the profit excluding stake.
4. Leave **Already settled** unchecked for an open bet. For a closed bet, check it and select a result. Wins and losses need a stake.
5. Choose **Save Bet** to return to the calculator or **Save & Add Another** to start a fresh entry. Review any unfamiliar spellings alongside suggested saved names.

The app keeps an unfinished new bet while you navigate between pages or edit another record. Drafts are held in memory until you save, discard or close the app.

## Automatic result tracking

Result tracking is optional, uses your own results API keys and currently proposes settlements for explicit review. To start:

1. Open **Settings → Result Tracking**. Obtain a personal API key from a provider below, enter it and select **Save API keys**. Windows saves the keys in a DPAPI-protected file, `%LOCALAPPDATA%\EV Bet Calculator\result_api_keys.dpapi`, scoped to your Windows user. If encryption is unavailable, newly entered keys apply for the current session. Alternatively set `CITO_API_KEY`, `API_SPORTS_API_KEY` or `ODDSPAPI_API_KEY` in your environment. Local saved keys take precedence. **Test connection** tries one fixture feed using the entered key or configured fallback. This can consume a provider request. Session counters track requests from this app, including failed attempts. They do not measure the provider's remaining quota.
2. In **Add New Bet**, or when editing a pending bet, choose **Find match** and select the sport and the fixture date in your computer's local time zone. Use **Search matches**, optionally filtering by team or tournament, then explicitly select the correct fixture. The picker displays local start times, the provider's last reported match status and UTC times when hovering over the start column. Searches cover every UTC date overlapping the selected local day. Cito CS2 uses its daily schedule for today's upcoming, live and completed matches, its results feed for earlier UTC dates and its upcoming schedule for future dates. The app fills the participants and tournament from the match and preserves the historically preferred sport spelling when available.
3. Choose a tracked market and outcome. For a map winner, select the map number. For a Cito series map handicap, select the signed half-map line for your chosen team. For **Total maps (Over/Under)**, select a half-map total and Over or Under. The confirmed match's best-of format controls the available lines. For **Round handicap (map)** or **Total rounds (map)**, select a map number, a half-round line and the team or Over/Under outcome. Both round markets include overtime. The total-round line also accepts a custom positive half-round value. Enter the bookmaker, odds and actual stake, then save. **Custom bet** is available for other selections, and **Unlink match** restores editable fixture fields and manual entry. Older linked matches may need to be searched again to confirm their best-of format before tracking a series handicap or total.
4. In **Pending Bets**, select **Check Results**. You can also enable **Auto-check while open** for the session. In **Result Tracking**, you can increase the standard and fast intervals. By default, automatic checks run every 30 minutes for map and match bets, with first checks delayed until an estimated finish (45 minutes per selected Cito map or set, 45 minutes for series handicaps and totals, four hours after start for tennis and most esports match winners, two for football and three for basketball, hockey, UFC or Call of Duty). By default, pending round bets are checked every five minutes during the first eight hours after a match's scheduled start, beginning five minutes after the scheduled start. Checks on each fixture share the same result response. Manual checks are available after the scheduled start. Ongoing match results can be refreshed manually after one minute, and the app proposes settlements when verified scores establish the outcome.
5. In **Review Results**, select a row to inspect the full evidence and check individual verified proposals. Choose **Review selected** and confirm the combined profit before settlement. Bets that need manual review stay pending. If a bet or link changes, refresh and check again. The database verifies the current bet against the proposal and guards the update against concurrent changes.

### Supported providers and markets

Availability depends on the competition, plan and the fields returned for each fixture. Choose **Custom bet** if the bookmaker's rules differ. The app leaves missing, contradictory or unplayed results for review. It does not infer a void for a cancellation, reschedule, walkover, retirement or two-way tie.

| API | Sports | Tracked markets |
|---|---|---|
| [Cito](https://www.citoapi.com/docs/api/cs2/live/) | CS2, Valorant | Match and map winners, series handicap, total maps, exact series and map scores, map round handicap and total, team rounds, regulation 1X2, round and pistol winners, race to rounds, first-half winner and 1X2, player kills and kill head-to-head |
| [Cito](https://dashboard.citoapi.com/docs/api/cs2/maps/) | CS2 | Total kills in a selected round, bomb detonations on a map |
| [Cito](https://docs.citoapi.com/docs/api/tennis/) | Tennis singles | Match winner, set winner, set handicap and total sets |
| [Cito](https://www.citoapi.com/mma-api/) | UFC | Fight winner. Search using MMA or UFC and the card's start date |
| [Cito](https://citoapi.com/docs/api/league-of-legends/) | LoL, Dota 2, Call of Duty | Match and map winners, map handicap, total maps, exact series score and game duration |
| Cito | LoL | First blood, tower, dragon, baron, herald or inhibitor, kill totals and handicaps, race to kills where proven |
| [OddsPapi](https://docs.oddspapi.io/coverage/sports) | CS2 | Match winner |
| OddsPapi | Dota 2, LoL, Rainbow Six Siege | Final match and map winners, exact score, final map handicap and total maps. Rainbow Six requires a complete set of 1-0 or 0-1 map results agreeing with the series |
| OddsPapi | Football | Regulation 1X2, handicap, goals and team totals, both teams to score, double chance and correct score |
| [API-Sports](https://api-sports.io/) | Football, ice hockey | Match winner, regulation markets listed above, half or period markets |
| [API-Sports](https://api-sports.io/documentation/basketball/v1) | Basketball | Match winner, regulation 1X2, spread and total points including OT, quarters, player points, rebounds, assists, combined points + rebounds + assists, made threes, steals and blocks |

**How to enter selections**

- Choose the map, set, half, quarter or period in the form. Period markets use that period alone and support winner, 1X2, total, team totals, handicap and both teams to score. Traditional sports wait for the full fixture result. Hockey and basketball two-way winners include overtime. Football winner requires agreement between regulation and final winners.
- Use half-lines for handicaps and totals. Game duration accepts whole and half minutes, with a tie left for review. Enter exact scores in the displayed order, for example `2-1`. Player bets require an exact unique handle or full name as reported by the provider. For head-to-head, enter `Player A vs Player B` and choose the first or second player.
- CS2 and Valorant use 12-round halves. Pistol 1 means round 1 and pistol 2 means round 13. A 6-6 half is a draw for 1X2. Map 1X2 treats 12-12 as a draw even if someone wins in overtime. Exact map scores, team rounds and map round handicaps and totals include overtime.
- A 5-3 score proves who won a race to five. At 6-5, the app needs the round order. Round history, kill counts and objectives can be absent, delayed or restricted. Detailed checks can use extra API requests. Each check groups bets by fixture and requests shooter history and basketball player statistics only when needed.
- Cito tennis uses standard BO3 and BO5 singles. If a schedule omits the format, the result must confirm it before set totals and handicaps can be graded. Tennis handicaps count sets. For esports, early series handicaps and totals require a confirmed odd best-of format and consistent completed maps.

For example, after Team A wins one map in a BO3, Team A +1.5 maps is mathematically won and Team B -1.5 maps is lost. After Team A takes a 1–0 lead, Team A -1.5 maps remains pending until it wins the second map or loses a map. The app checks every possible remaining series outcome from the verified completed-map count. A change to the match's confirmed best-of format requires renewed review.

For total maps, a BO3 tied 1–1 guarantees a third map, so Over 2.5 wins and Under 2.5 loses. A 2–0 finish produces the opposite results. BO5 supports 3.5 and 4.5 total maps, and BO7 supports 4.5, 5.5 and 6.5 total maps.

For round bets, a live 11–8 map score guarantees at least 21 rounds under the standard first-to-13 format, so Over 20.5 rounds wins and Under 20.5 loses. CS2 uses repeated MR3 overtime and Valorant uses win-by-two overtime. The app considers every possible final round difference, including overtime, before proposing a round handicap result. Live data coverage and delays depend on the provider and competition. See [CS2 live score data](https://www.citoapi.com/docs/api/cs2/live/) and [Valorant live score data](https://www.citoapi.com/docs/api/valorant/live/).

Fixture lookup tries configured providers in priority order (Cito, API-Sports, OddsPapi). Result checks use the provider tied to the saved fixture. Requests are grouped across multiple bets on the same fixture, paced and limited per provider. The app caches lookups and results within the current session, waits before retrying failures and uses a longer interval for automatic rechecks. Limits and caches reset with the application or relevant credential changes. Provider-side limits and account terms still apply. The free plans are intended for personal, noncommercial use or evaluation, subject to each provider's terms and competition availability. [Cito terms](https://citoapi.com/terms/), [API-Sports terms](https://api-sports.io/terms), [OddsPapi terms](https://oddspapi.io/en/legal/terms).

### Comparing historical odds

1. Choose a sport and bet timing in **EV Calculator**. Team, tournament and bookmaker filters apply to both prices.
2. Enter decimal odds in either card or click a historical row. The first click fills **Odds A**, then the next fills **Odds B**. Choose a target above the table to replace a specific price. With the table focused, use the arrow keys and Enter or Space to pick a row.
3. Check the highlighted rows and sample sizes. Both win rate columns remain visible. EV and sample counts use the selected timing. **Minimum bets** hides table rows only. **Clear odds** keeps your filters, and **Reset filters** keeps your prices.

The break-even rate is 1 divided by the decimal odds. The adjusted rate blends the historical win rate with 50 bets' worth of weight at break-even. For example, two wins in three bets at 2.00 give a 66.67% historical win rate, a 50.94% adjusted rate and +1.89% estimated EV. With no matching wins or losses the calculator shows only break-even.

Sample labels are descriptive counts. Very small means 1–9 bets, small means 10–49, moderate means 50–199, and large means 200 or more. They do not measure predictive accuracy.

### Settlement history and statistics

- The fixed sidebar shows the total number of pending bets and the time of the last successful refresh. Each page has independent filters. The calculator updates as you type. Open **View changes** on that page to see historical odds updates.
- In **Pending Bets**, choose a tracking group, search, or filter by sport and bookmaker. **Ready** shows proposed results, and **Needs review** shows problems to investigate. The default order puts these two groups first. The list and card views share their filters.
- Select a row to read its details and edit it. In **History**, filter by recorded date, sport, tournament, bookmaker or result. Dates are inclusive and use local time. Click a heading to sort, or use **Sort by** for additional fields. Switching pages preserves filters and page numbers for the session.
- **Export history** writes all matching settled bets in the current sort order, across all pages. The exported Excel or CSV file uses original timestamps and omits internal IDs. It is a report, separate from the MATCHBET import format.
- Select **Win**, **Lose** or **Void**, check the profit preview and choose **Confirm Settlement**. A void closes the bet with zero profit and keeps it in history. **Delete Bet** has a separate confirmation and permanently removes the record.
- Void bets count toward closed bets and total records. Win rate and historical EV use wins and losses only. Settled ROI is recorded win/loss profit divided by corresponding positive stakes with known profit, excluding void stakes.
- In **Statistics**, choose **All time**, the last 7, 30 or 90 days including today, or an inclusive **Custom** range. Dates use the local time the bet was recorded. All-time totals include undated bets. The chart and drawdown require a date and a known win or loss profit.
- Hover over **Cumulative profit** or focus the chart and use the arrow keys to inspect daily, weekly or monthly changes. Weeks start on Monday. Max drawdown measures the largest drop from a previous peak starting at zero, using recorded timestamps even on the monthly chart. Bets recorded at the same instant are combined.
- **Total wagered** and **Average stake** include positive stakes on open bets and exclude voids. **Average odds** uses valid decimal odds across the current selection.
- Group by sport, tournament, team, bookmaker, market, live versus pre-match, or odds range. Click a heading to sort. Double-click a row to filter the dashboard, then double-click again to show all groups. The team breakdown counts the selected team once. Totals and ambiguous selections without a clear team stay under **No identified team**.
- The history result tooltip and editable bet form show settlement source, settlement timestamp and evidence/note when available. API evidence is recorded when the reviewed proposal is accepted.
- Existing Firestore documents retain their original fields, recorded profits and 12-field row representation. New links add optional fixture and participant IDs, UTC start time, structured market and settlement metadata. Older history is never linked automatically using its import or creation date. Manual edits using earlier app versions that change a linked bet's text invalidate its automated proposal.

## Tests

Run the regression suite without Firebase credentials or cloud writes:

```bash
python -B -m unittest discover -s tests -v
```

Tests use a fake Firestore server, mocked results API responses and headless Qt. Coverage includes legacy workflows, provider response parsing, fixture linking/relinking, result checks and review, conditional settlement, quota handling, protected key storage, Void metrics and background task shutdown. To run the source application's offline self-test:

```bash
python -B src/main.py --smoke-test smoke-result.json
```
