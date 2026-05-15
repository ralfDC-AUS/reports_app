# TRANSFER_CHECKLIST.md

Use this checklist when moving the project from the old Mac to the new Mac.

## 1. Recommended Folder on the New Mac

Copy the project to:

```bash
~/Documents/Playground/report_app
```

If you want cross-device syncing, recommended working folder instead:

```bash
~/Dropbox/Projects/report_app
```

## 2. Copy These Files / Folders

Copy the core project files:

- `app.py`
- all `*.py` application modules
- `templates/`
- `static/`
- `requirements.txt`
- `README.md`
- `SETUP_NEW_MAC.md`
- `TRANSFER_CHECKLIST.md`
- `GITHUB_DROPBOX_SETUP.md`
- `.env.example`
- `AGENTS.md`

Copy these data seed files if you want the same working masters available immediately:

- `data/WH SOH Update Template.xlsx`
- `data/ProductExport-4-05-2026.csv`
- other product export files you still rely on
- `data/Sample WH Code seeesvee.csv`
- `data/products_allfeed.csv`

## 3. Do Not Copy These by Default

These are machine-specific, sensitive, or disposable:

- `.venv/`
- `generated/`
- `data/gmail_token.json`
- `data/gmail_oauth_state.json`
- `data/settings.json`
- `data/supplier_orders.db`
- `data/playwright_sessions/`
- `data/playwright_logs/`
- `data/playwright_control/`
- temporary Cin7 test scripts:
  - `tmp_cin7_*.py`
- `.DS_Store`

## 4. Secrets / Configs You Must Recreate or Re-enter

Recreate safely on the new Mac:

- `.env`
- Cin7 API username
- Cin7 API key
- Gmail OAuth client ID and client secret
- Gmail token via reconnect
- supplier FTP/FTPS/SFTP credentials
- Google Sheet URL/GID if needed
- any supplier feed URLs or tokens if they are not already stored safely elsewhere

## 5. Commands to Run on the New Mac

From a clean terminal:

```bash
cd ~/Documents/Playground/report_app
python3 -m venv .venv
source .venv/bin/activate
pip install --upgrade pip
pip install -r requirements.txt
python -m playwright install chromium
cp .env.example .env
```

If you are using the Dropbox working copy, use:

```bash
cd ~/Dropbox/Projects/report_app
```

Then run the app:

```bash
PORT=8000 python app.py
```

## 6. How to Confirm the App Is Working

Check the site opens:

- `http://localhost:8000`

Then verify these routes:

- `/`
- `/products-sold`
- `/warehouse-soh`
- `/supplier-orders`
- `/dropship-orders`
- `/settings`
- `/health`

Use a safe route check if needed:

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

## 7. Manual Steps You Will Likely Need

- reconnect Gmail in the dropship app
- re-enter supplier FTP/FTPS/SFTP credentials in Settings
- re-enter or verify supplier feed URLs in Settings
- log into supplier websites again for Playwright/browser-assisted ordering
- verify any saved seed files are present under `data/`
- if using GitHub + Dropbox, wait for Dropbox to finish syncing before switching Macs
- if using GitHub + Dropbox, do not run the same live working copy on two Macs at once

## 8. Important Transfer Risks Found

- old project contained local token files and machine-specific browser sessions
- old project had source defaults that needed secret scrubbing before transfer
- Warehouse SOH logic previously had old-Mac fallback paths; those have now been made local-project based
- SQLite database and generated reports are local operational state, not portable truth

## 9. Ready-To-Use New Mac Prompt

The copy-ready Codex prompt is in:

- `SETUP_NEW_MAC.md`

## 10. GitHub + Dropbox Workflow

If you want this project available across Macs:

1. create a **private** GitHub repository
2. keep the active working copy in:

```bash
~/Dropbox/Projects/report_app
```

3. initialize Git in that working copy
4. commit and push code to GitHub
5. keep sensitive/local runtime files out of GitHub and preferably out of Dropbox sync too

Read:

- `GITHUB_DROPBOX_SETUP.md`

See the section:

- `PROMPT TO PASTE INTO CODEX ON THE NEW MAC`
