# Cin7 Tool Suite

Local Flask/Python operations suite for Cin7 Omni workflows, warehouse prep, supplier ordering, and Gmail-assisted dropship handling.

## What This Project Contains

- Flask web app entry point: `app.py`
- SQLite data store for supplier-ordering workflows
- Cin7 Omni integrations for read, preview, and selected write actions
- Google Sheets connectivity for DVD adjustments
- Gmail OAuth + Gmail send/draft support for dropship emails
- Supplier feed ingestion from uploads, HTTP URLs, FTP, FTPS, and SFTP
- Playwright browser-assisted supplier ordering sessions for selected suppliers
- Excel workbook generation and review flows using `openpyxl`

## Main App Areas

- `Products Sold Report Builder`
- `Cin7 DVD Adjustments`
- `Warehouse SOH Update`
- `PP Code Lookup`
- `Calvista and Claredale Dropship Orders`
- `Supplier Ordering Dashboard`
- `Bin Location Helper`
- `Supplier File Download`
- `Settings`
- `Health Check`

## Project Entry Point

- Main Flask app: `app.py`
- Default run command:

```bash
.venv/bin/python app.py
```

- Default URL:

```text
http://localhost:8000
```

## Python and Dependencies

- Current local venv Python version detected: `3.9.6`
- Dependency manager: `pip` with `requirements.txt`
- Main dependency file: `requirements.txt`

## Key Libraries in Use

- `Flask`
- `Flask-SQLAlchemy`
- `Flask-Migrate` (installed, but migrations are not the main active workflow)
- `requests`
- `python-dotenv`
- `openpyxl`
- `paramiko`
- `playwright`
- Google API client libraries for Gmail OAuth/send

## Common Commands

Create virtual environment:

```bash
python3 -m venv .venv
```

Install dependencies:

```bash
.venv/bin/pip install -r requirements.txt
```

Install Playwright browser:

```bash
.venv/bin/playwright install chromium
```

Run the Flask app:

```bash
PORT=8000 .venv/bin/python app.py
```

Quick route sanity check:

```bash
.venv/bin/python - <<'PY'
import os, sys
sys.path.insert(0, os.getcwd())
from app import app
client = app.test_client()
for route in ["/", "/products-sold", "/warehouse-soh", "/supplier-orders", "/dropship-orders"]:
    response = client.get(route)
    print(route, response.status_code)
PY
```

## Important Local State

This app stores a lot of local-only operational state. Do not assume these should be committed or transferred automatically.

Examples:

- `.env`
- `data/settings.json`
- `data/gmail_token.json`
- `data/gmail_oauth_state.json`
- `data/supplier_orders.db`
- `data/playwright_sessions/`
- `data/playwright_logs/`
- `data/playwright_control/`
- `generated/`

## Transfer Notes

Read these files before moving the project to a new Mac:

- `SETUP_NEW_MAC.md`
- `TRANSFER_CHECKLIST.md`
- `GITHUB_DROPBOX_SETUP.md`
- `.env.example`
- `AGENTS.md`

## Recommended Multi-Device Workflow

Best setup for this project:

- use a **private GitHub repository** for source control and rollback
- use a **Dropbox-synced working folder** for convenience across Macs

Recommended working folder:

```text
~/Dropbox/Projects/report_app
```

Important:

- do **not** sync or commit sensitive local state blindly
- treat `.env`, Gmail tokens, Playwright sessions, local SQLite DB files, and generated output as machine-specific unless you intentionally recreate them
- avoid running the same live working copy on two Macs at the same time to reduce Dropbox conflict files

## Safety Notes

- Do not expose real API keys, OAuth secrets, supplier passwords, or tokens in source control.
- Do not run live Cin7 updates or supplier ordering actions on a new machine until setup has been verified.
- Treat Playwright session folders and Gmail token files as sensitive local machine state.
# reports_app
