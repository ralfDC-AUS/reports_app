# AGENTS.md

## Project Summary

This repository is a local Flask/Python operations suite for Cin7 Omni workflows.

It includes:

- sales/order fetch and matching from Cin7 Omni
- warehouse stock preparation and adjustment previews
- Products Sold report generation
- supplier feed downloads and parsing
- Gmail-assisted dropship ordering
- Playwright browser-assisted supplier ordering
- SQLite-backed supplier ordering state

## Main Entry Point

- `app.py`

## Important Commands

Create venv:

```bash
python3 -m venv .venv
source .venv/bin/activate
```

Install dependencies:

```bash
pip install -r requirements.txt
```

Install Playwright browser:

```bash
python -m playwright install chromium
```

Run app:

```bash
PORT=8000 python app.py
```

Route sanity check:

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

## Do-Not-Touch Rules

- Do not remove or refactor business logic unless the user explicitly asks.
- Do not silently change supplier matching logic, branch mapping logic, or email wording.
- Do not assume saved local data files are disposable.
- Do not overwrite user-uploaded template/master files without explicit reason.

## Safety Rules for Cin7 / Supplier Automation

- Prefer read-only validation first.
- Do not make real Cin7 updates unless explicitly requested.
- Do not create, split, backorder, dispatch, or modify real sales orders unless explicitly requested.
- Do not send real supplier emails or place supplier website orders unless explicitly requested.
- Never click final checkout, place-order, or payment actions in supplier automation unless explicitly requested.
- Treat Gmail send, Cin7 write actions, and supplier browser automation as high-risk.

## Testing Expectations

When making setup or UI changes:

- run lightweight route checks where possible
- prefer non-destructive test client checks
- avoid live Cin7 writes during routine setup work
- verify rendered templates still load

When changing integration wiring:

- validate credentials and configuration first
- use safe previews or dry-run paths where available

## Secrets and Local State

- Never place real credentials in source code.
- Never print or commit live API keys, OAuth secrets, tokens, cookies, or supplier passwords.
- Treat these files as sensitive local state:
  - `.env`
  - `data/settings.json`
  - `data/gmail_token.json`
  - `data/gmail_oauth_state.json`
  - `data/playwright_sessions/`
  - `data/playwright_logs/`

## Transfer Reminder

On a new machine:

- recreate `.venv`
- reinstall requirements
- reinstall Playwright browsers
- recreate `.env`
- reconnect Gmail
- re-enter supplier credentials/settings as needed

If the user is using GitHub + Dropbox:

- prefer a Dropbox working copy such as `~/Dropbox/Projects/report_app`
- assume GitHub is the code history source of truth
- do not suggest syncing secrets or browser session folders blindly
- remind the user to use one active machine at a time for the same Dropbox working copy

## Setup-Only Guidance for Codex

If the user asks for machine setup or transfer support:

- focus on environment recreation
- fix only setup/boot/runtime issues
- avoid refactoring or workflow redesign
- prefer documenting manual recreate steps over copying sensitive state blindly
