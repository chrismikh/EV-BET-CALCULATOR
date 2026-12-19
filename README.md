# EV Bet Calculator

A Python desktop application for tracking and analyzing sports & esports bets. Uses a Firebase Firestore backend via the REST API to store all bet data and calculates **Expected Value (EV)** using Bayesian shrinkage to help decide which odds are worth betting on. Authentication is handled seamlessly via Google OAuth.

## Features

- **Firebase Firestore Database** — all bet data is stored in the cloud and synced securely using Google OAuth authentication.
- **Add & manage bets** — searchable suggestions from saved bets, spelling confirmation, match-winner shortcuts, and custom selections
- **Pending bets** — paginated cards and quick settlement with profit auto-calculated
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

Column J may contain a Provider; it defaults to `BetBy` when omitted. Decimal odds must be finite and at least 1, and stakes must be finite and nonnegative. Results must be `Win`, `Lose`, or blank for pending bets. Missing settled profit is calculated from odds and stake; pending profit is zero.

The entire workbook is validated before writes begin. Invalid rows are reported with their spreadsheet row number. Imports use atomic batches of up to 100 rows. If a later batch fails, earlier batches remain saved and the import can be retried: unchanged rows are skipped without overwriting later manual edits. Identical rows within one workbook remain separate bets. Changed spreadsheet rows are imported as new bets. This deduplication applies to imports made by this version; it cannot identify older imports that used random IDs.

## Tests

Run the regression suite without Firebase credentials or cloud writes:

```bash
python -B -m unittest discover -s tests -v
```

Tests use a fake Firestore server and headless Qt to cover empty statistics, filtering, full bet edits, stake settlement, refresh failures, numeric validation, precision, import retries, pagination, and background task shutdown.
