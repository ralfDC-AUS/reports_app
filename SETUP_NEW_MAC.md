# SETUP_NEW_MAC.md

This guide is for moving the `report_app` project to a new Mac safely, without exposing secrets and without accidentally running destructive Cin7 or supplier actions before setup is verified.

## 1. Recommended Destination on the New Mac

Recommended path:

```bash
~/Documents/Playground/report_app
```

If you use a different path, update commands accordingly.

If you want this project available across multiple Macs, preferred working path:

```bash
~/Dropbox/Projects/report_app
```

For the GitHub + Dropbox workflow, also read:

- `GITHUB_DROPBOX_SETUP.md`

## 2. Required Software

Install these first on the new Mac:

- Xcode Command Line Tools
- Homebrew
- Python 3.11 or Python 3.10 recommended
- Git

Optional but useful:

- Visual Studio Code or another editor

## 3. Homebrew Requirements

Suggested install commands:

```bash
xcode-select --install
```

Then:

```bash
/bin/bash -c "$(curl -fsSL https://raw.githubusercontent.com/Homebrew/install/HEAD/install.sh)"
brew install python@3.11 git
```

If you plan to troubleshoot Playwright/browser automation locally, also useful:

```bash
brew install --cask google-chrome
```

## 4. Python Version

The old Mac project venv was using:

- `Python 3.9.6`

Recommended on the new Mac:

- `Python 3.11`

This project should be recreated with a fresh virtual environment on the new machine rather than copying `.venv/`.

## 5. Create the Virtual Environment

From the project root:

```bash
cd ~/Documents/Playground/report_app
python3 -m venv .venv
source .venv/bin/activate
```

If your working copy is in Dropbox:

```bash
cd ~/Dropbox/Projects/report_app
python3 -m venv .venv
source .venv/bin/activate
```

If `python3` points to the wrong version, use your installed Python explicitly, for example:

```bash
/opt/homebrew/bin/python3.11 -m venv .venv
source .venv/bin/activate
```

## 6. Install Dependencies

Install from `requirements.txt`:

```bash
pip install --upgrade pip
pip install -r requirements.txt
```

Current dependency manager for this project:

- `pip`
- `requirements.txt`

## 7. Playwright Setup

This project uses Playwright for browser-assisted supplier ordering.

Install the Chromium browser bundle:

```bash
python -m playwright install chromium
```

If browser automation later fails because of missing system dependencies, run:

```bash
python -m playwright install --with-deps chromium
```

Note:

- existing Playwright browser session folders from the old Mac should not be trusted as portable login state
- plan to log in again manually on the new Mac

## 8. Environment Variables

Create `.env` from `.env.example`:

```bash
cp .env.example .env
```

Then edit `.env` and fill in only the values you truly want to store there.

Important:

- not every app setting in this project is env-driven
- many business settings are stored in `data/settings.json` or entered through the Settings page
- do not paste real secrets into source code files

## 9. Files You Should Copy Into the Project

These are usually worth copying into the new Mac project folder if you want the same seed files:

- `data/WH SOH Update Template.xlsx`
- current product export seed file(s), for example:
  - `data/ProductExport-4-05-2026.csv`
  - `data/ProductExport-14-05-2026.csv`
  - `data/ProductExport-9-05-2026.csv`
- PP Code lookup source file(s), for example:
  - `data/Sample WH Code seeesvee.csv`
  - `data/products_allfeed.csv`

## 10. Files You Should Usually Recreate Instead of Copying

These contain machine-specific state, tokens, or stale generated output:

- `.venv/`
- `generated/`
- `data/gmail_token.json`
- `data/gmail_oauth_state.json`
- `data/settings.json` unless you intentionally want to transfer local settings securely
- `data/supplier_orders.db`
- `data/playwright_sessions/`
- `data/playwright_logs/`
- `data/playwright_control/`

## 11. Where Supplier Feed Files Should Live

Manual or saved data files should live under:

```text
report_app/data/
```

Generated supplier downloads and reports are written to:

```text
report_app/generated/
```

The app can also download live supplier files from:

- HTTP/HTTPS URLs
- FTP
- FTPS
- SFTP

Those connection details are managed through the app Settings page and/or local settings state.

## 12. How to Run the Flask App

From the project root:

```bash
source .venv/bin/activate
PORT=8000 python app.py
```

Then open:

```text
http://localhost:8000
```

## 13. Safe Smoke Tests Before Using Real Workflows

Use these checks first.

### Route sanity check

```bash
python - <<'PY'
import os, sys
sys.path.insert(0, os.getcwd())
from app import app
client = app.test_client()
for route in ["/", "/products-sold", "/warehouse-soh", "/supplier-orders", "/dropship-orders", "/settings", "/health"]:
    response = client.get(route)
    print(route, response.status_code)
PY
```

### Cin7 configuration check without destructive actions

Preferred non-destructive checks:

1. Open `/health`
2. Open `Supplier Ordering Dashboard`
3. Use `Fetch New Cin7 Supplier Orders`

That route now validates Cin7 API credentials before starting the longer fetch, so invalid credentials should fail fast instead of hanging silently.

Avoid:

- running warehouse pushes
- sending real Gmail messages
- running real supplier ordering automation
- making real Cin7 updates

until setup is verified

## 14. Google / Gmail Setup on the New Mac

If you want in-app Gmail draft/send support again:

1. Re-enter or recreate Gmail OAuth client settings if needed
2. Open `Calvista and Claredale Dropship Orders`
3. Use `Connect Gmail`
4. Complete OAuth in the browser

This will recreate a fresh local Gmail token on the new Mac.

## 15. Supplier Browser Automation Setup on the New Mac

For browser-assisted ordering:

1. Confirm Playwright is installed
2. Recreate any supplier automation configs if missing
3. Manually log into supplier websites again
4. Treat old Mac Playwright session folders as non-portable

## 16. Common Troubleshooting

### `ModuleNotFoundError`

You are probably not inside the project venv.

```bash
source .venv/bin/activate
pip install -r requirements.txt
```

### Playwright browser missing

```bash
python -m playwright install chromium
```

### Gmail draft/send not working

- check Gmail OAuth client values
- reconnect Gmail in the app
- remove stale local token files and reconnect if needed

### Cin7 fetch fails immediately

- check `.env`
- check Settings page values
- confirm API username and connection key are correct
- confirm the new Mac can reach `https://api.cin7.com`

### Supplier downloads fail

- check FTP/FTPS/SFTP host, port, username, password, and remote path
- re-enter them in Settings
- test from the Health Check page

### Warehouse SOH push preview fails

- confirm you uploaded the current Cin7 stock export file
- required branch headers for the Warehouse stock comparison are:
  - `Code`
  - `Windsor`
  - `Claredale`
  - `Warehouse`
  - `LonandLIL`
  - `Calvista`

### Old-Mac absolute path issues

This project has already been adjusted so the main Warehouse fallback files no longer depend on old `Downloads` paths. If anything else still references the old Mac, search for:

```bash
rg "/Users/"
```

## 17. PROMPT TO PASTE INTO CODEX ON THE NEW MAC

Copy and paste this into Codex on the new Mac after the project folder has been copied:

```text
I have transferred a local Flask/Python project to this Mac.

Please do the following and stay focused on setup only:

1. Read these files first:
   - README.md
   - SETUP_NEW_MAC.md
   - TRANSFER_CHECKLIST.md
   - GITHUB_DROPBOX_SETUP.md
   - .env.example
   - AGENTS.md

2. Inspect the transferred project structure.

3. Create the virtual environment if missing.

4. Install dependencies from requirements.txt.

5. Install Playwright Chromium if this project uses Playwright.

6. Help me recreate the .env file safely from .env.example without exposing secrets in source code.

7. Check whether any required local files are missing, including:
   - warehouse template files
   - product export files
   - PP lookup master files
   - Gmail OAuth/token files if needed
   - supplier connection settings if needed

8. Check whether any setup problems remain from the transfer, such as:
   - broken absolute paths
   - missing local SQLite files
   - missing browser automation dependencies
   - missing Google/Gmail setup

9. Run safe, non-destructive checks only:
   - route sanity checks
   - environment/config checks
   - startup checks

10. Run the Flask app locally.

11. Fix setup-only errors you find.

12. Do not refactor business logic.

13. Do not make real Cin7 updates, real supplier orders, destructive actions, or live browser-ordering actions unless I explicitly ask later.

14. Do not print or commit real secrets.
```
