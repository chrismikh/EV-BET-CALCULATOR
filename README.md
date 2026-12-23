# EV Bet Calculator

A Python desktop application for tracking and analyzing sports & esports bets. Uses a Firebase Firestore backend via the REST API to store all bet data and calculates **Expected Value (EV)** using Bayesian shrinkage to help decide which odds are worth betting on. Authentication is handled seamlessly via Google OAuth.

## Features

- **Firebase Firestore Database** — all bet data is stored in the cloud and synced securely using Google OAuth authentication.
- **Add & manage bets** — searchable suggestions from saved bets, spelling confirmation, match-winner shortcuts, and custom selections
- **Pending bets** — paginated cards, linked fixture result checks, reviewable settlement proposals and quick manual settlement
- **Historical Odds** — check one or two prices with break-even win rates, historical win rates, estimated EV, and sample sizes
- **Statistics** — filterable settled ROI, profit, win rates, all-date summaries, and sport/tournament breakdowns
- **Data migration** — validated, batched imports from `.xlsx` spreadsheets with safe retries
- **Dark / Light theme** — switchable from settings
- **Database management** — reset / delete all data from the settings dialog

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
To import data from an existing `.xlsx` spreadsheet, go to **Settings → Migration** and select your file. The expected column layout is:

| A | B | C | D | E | F | G | H | I |
|---|---|---|---|---|---|---|---|---|
| Sport | Tournament | Matchup | Bet | Live Status | Odds | Bet Amount (€) | Result (Win/Lose) | Profit |

Column J may contain a Provider; it defaults to `BetBy` when omitted. Decimal odds must be finite and at least 1, and stakes must be finite and nonnegative. Results may be `Win`, `Lose`, `Void`, or blank for pending bets. Missing win/loss profit is calculated from odds and stake. Pending and void profit is zero.

The entire workbook is validated before writes begin. Invalid rows are reported with their spreadsheet row number. Imports use atomic batches of up to 100 rows. If a later batch fails, earlier batches remain saved and the import can be retried: unchanged rows are skipped without overwriting later manual edits. Identical rows within one workbook remain separate bets. Changed spreadsheet rows are imported as new bets. This deduplication applies to imports made by this version; it cannot identify older imports that used random IDs.

## Automatic result tracking

Result tracking is optional, uses your own results API keys and currently proposes settlements for explicit review. To start:

1. Open **Settings → Result APIs**. Obtain a personal API key from a provider below, enter it and select **Save API Keys**. Windows saves the keys in a DPAPI-protected file, `%LOCALAPPDATA%\EV Bet Calculator\result_api_keys.dpapi`, scoped to your Windows user. If encryption is unavailable, newly entered keys apply for the current session. Alternatively set `CITO_API_KEY`, `API_SPORTS_API_KEY` or `ODDSPAPI_API_KEY` in your environment. Local saved keys take precedence.
2. In **Add Bet**, or when editing a pending bet, select the sport and the fixture date in your computer's local time zone. Use **Search API matches**, optionally filtering by team or tournament, then explicitly select the correct fixture. The picker displays local start times, the provider's last reported match status and UTC times when hovering over the start column. Searches cover every UTC date overlapping the selected local day. Cito CS2 uses its daily schedule for today's upcoming, live and completed matches, its results feed for earlier UTC dates and its upcoming schedule for future dates. The app fills the participants and tournament from the match and preserves the historically preferred sport spelling when available.
3. Choose a tracked market and outcome. For a map winner, select the map number. For a Cito CS2 or Valorant map handicap, select the signed half-map line for your chosen team. For **Total maps (Over/Under)**, select a half-map total and Over or Under. The confirmed match's best-of format controls the available lines. For **Round handicap (map)** or **Total rounds (map)**, select a map number, a half-round line and the team or Over/Under outcome. Both round markets include overtime. The total-round line also accepts a custom positive half-round value. Enter the bookmaker, odds and actual stake, then save. **Custom / manual** is available for other selections, and **Unlink match** restores editable fixture fields and manual entry. Older linked matches may need to be searched again to confirm their best-of format before tracking a series handicap or total.
4. In **Pending Bets**, select **Check Results**. You can also enable **Auto-check while open** for the session. Automatic checks run every 30 minutes for map and match bets, with first checks delayed until an estimated finish (45 minutes per selected map for Cito CS2 and Valorant map-winner bets, 45 minutes for Cito series map handicaps and totals, four hours after start for esports match winners, two for football and three for basketball or hockey). Pending round bets are checked every five minutes during the first eight hours after a match's scheduled start, beginning five minutes after the scheduled start. Checks on each fixture share the same result response. Manual checks are available after the scheduled start. Ongoing match results can be refreshed manually after one minute, and the app proposes settlements when verified scores establish the outcome.
5. In **Review Results**, inspect the score evidence and check the individual proposals to accept. Only checked, valid proposals are saved. If a bet or link changes, refresh and check again. The database verifies the current bet against the proposal and guards the update against concurrent changes.

### Supported providers and markets

The adapters use documented response formats and require sufficient verified final score data. Coverage depends on the provider, competition, history window and API key plan. The table lists the markets available for fixture links in this version. Real accounts and competition coverage have not been tested with live keys.

| API | Sports | Markets | Published free allowance |
|---|---|---|---|
| [Cito](https://citoapi.com/pricing/) | CS2, Valorant | Two-way match winner, map winner, series map handicap and total maps, individual-map round handicap and total rounds (half-lines) | 500 requests/month |
| [OddsPapi](https://oddspapi.io/en/pricing) | CS2 | Two-way match winner | 250 requests/month |
| [OddsPapi](https://oddspapi.io/en/pricing) | Dota 2, LoL | Two-way match winner, map winner | Shared allowance |
| [OddsPapi](https://oddspapi.io/en/pricing) | Football | Regulation 1X2 | Shared allowance |
| [API-Sports](https://api-sports.io/) | Football, basketball, ice hockey | Two-way match winner, regulation 1X2 | 100 requests/day per API |

API-Sports basketball and hockey two-way markets use the final score, including overtime where applicable. Football two-way results are proposed only when regulation and final winners agree. The 1X2 market requires regulation scores. Map winners require verified scores for the specific completed map (maps 1–5). For Cito CS2 and Valorant, completed maps can be reviewed during an ongoing series, as can series map handicaps and totals whose outcome is decided. Round markets can also be reviewed during an individual map when Cito supplies its verified live round score. The match-winner market still requires the final series result. Regulation-only round markets, whole-number and quarter handicap or total lines, qualification, tennis sets, other unsupported markets, draws in two-way markets, cancellations, unplayed maps, reschedules and ambiguous results require manual review.

For example, after Team A wins one map in a BO3, Team A +1.5 maps is mathematically won and Team B -1.5 maps is lost. After Team A takes a 1–0 lead, Team A -1.5 maps remains pending until it wins the second map or loses a map. The app checks every possible remaining series outcome from the verified completed-map count. A change to the match's confirmed best-of format requires renewed review.

For total maps, a BO3 tied 1–1 guarantees a third map, so Over 2.5 wins and Under 2.5 loses. A 2–0 finish produces the opposite results. BO5 supports 3.5 and 4.5 total maps, and BO7 supports 4.5, 5.5 and 6.5 total maps.

For round bets, a live 11–8 map score guarantees at least 21 rounds under the standard first-to-13 format, so Over 20.5 rounds wins and Under 20.5 loses. CS2 uses repeated MR3 overtime and Valorant uses win-by-two overtime. The app considers every possible final round difference, including overtime, before proposing a round handicap result. Live data coverage and delays depend on the provider and competition. See [CS2 live score data](https://www.citoapi.com/docs/api/cs2/live/) and [Valorant live score data](https://www.citoapi.com/docs/api/valorant/live/).

Fixture lookup tries configured providers in priority order (Cito, API-Sports, OddsPapi). Result checks use the provider tied to the saved fixture. Requests are grouped across multiple bets on the same fixture, paced and limited per provider. The app caches lookups and results within the current session, waits before retrying failures and uses a longer interval for automatic rechecks. Limits and caches reset with the application or relevant credential changes. Provider-side limits and account terms still apply. The free plans are intended for personal, noncommercial use or evaluation, subject to each provider's terms and competition availability. [Cito terms](https://citoapi.com/terms/), [API-Sports terms](https://api-sports.io/terms), [OddsPapi terms](https://oddspapi.io/en/legal/terms).

### Settlement history and statistics

- **Win / Lose** calculates profit from the stored odds and stake. **Void** closes a bet with zero profit and keeps it in history. **Delete Bet** is a distinct action.
- Void bets count toward closed bets and total records. Win rate and historical EV use wins and losses only. Settled ROI is recorded win/loss profit divided by corresponding positive stakes with known profit, excluding void stakes.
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
