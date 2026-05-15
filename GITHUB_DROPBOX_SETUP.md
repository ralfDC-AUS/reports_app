# GITHUB_DROPBOX_SETUP.md

Use this guide if you want the project available across Macs using:

- a **private GitHub repository** for code history
- a **Dropbox working folder** for convenience

This project is a poor fit for blindly syncing every file because it contains secrets, tokens, local databases, generated output, and browser session state.

## 1. Recommended Structure

Use this layout on both Macs:

```text
~/Dropbox/Projects/report_app
```

Use GitHub as the source-of-truth for code, and Dropbox as the working-folder sync layer.

## 2. One-Time Rule That Matters

Use **one active machine at a time** for this project.

That means:

- do not edit and run the same Dropbox-synced working copy on two Macs at once
- let Dropbox finish syncing before opening the project on the other Mac

This reduces:

- Dropbox conflict files
- stale local database state
- broken browser automation sessions

## 3. What Should Go to GitHub

Safe to version-control:

- application source files
- `templates/`
- `static/`
- `requirements.txt`
- `README.md`
- `SETUP_NEW_MAC.md`
- `TRANSFER_CHECKLIST.md`
- `GITHUB_DROPBOX_SETUP.md`
- `.env.example`
- `AGENTS.md`
- reusable non-secret seed files under `data/` that you intentionally want to keep

## 4. What Should Stay Local

Do **not** commit these to GitHub.
Do **not** rely on Dropbox for them unless you intentionally accept the risk.

- `.env`
- `.venv/`
- `generated/`
- `data/settings.json`
- `data/gmail_token.json`
- `data/gmail_oauth_state.json`
- `data/supplier_orders.db`
- `data/playwright_sessions/`
- `data/playwright_logs/`
- `data/playwright_control/`
- temporary Cin7 experiment scripts like `tmp_cin7_*.py`

## 5. Safest Way To Prepare the Old Mac Copy

Create a clean copy first instead of dragging the whole live folder.

Example:

```bash
mkdir -p ~/Dropbox/Projects
rsync -av \
  --exclude '.env' \
  --exclude '.venv' \
  --exclude '__pycache__' \
  --exclude 'generated' \
  --exclude 'data/settings.json' \
  --exclude 'data/gmail_token.json' \
  --exclude 'data/gmail_oauth_state.json' \
  --exclude 'data/supplier_orders.db' \
  --exclude 'data/playwright_sessions' \
  --exclude 'data/playwright_logs' \
  --exclude 'data/playwright_control' \
  --exclude '.DS_Store' \
  --exclude 'tmp_cin7_*.py' \
  ~/Documents/Playground/report_app/ \
  ~/Dropbox/Projects/report_app/
```

This gives you a Dropbox-safe working copy without copying the most sensitive or machine-specific runtime state.

## 6. Initialize a Private GitHub Repository

This folder is not currently a Git repository, so the clean sequence is:

1. Create a new **private** repository on GitHub.
2. Do **not** add a README there if you want to push this folder cleanly.
3. In the Dropbox working copy:

```bash
cd ~/Dropbox/Projects/report_app
git init
git branch -M main
git add .
git commit -m "Initial transfer-ready project import"
git remote add origin git@github.com:YOUR_USERNAME/YOUR_PRIVATE_REPO.git
git push -u origin main
```

If you prefer HTTPS:

```bash
git remote add origin https://github.com/YOUR_USERNAME/YOUR_PRIVATE_REPO.git
git push -u origin main
```

## 7. New Mac Setup Options

### Option A: Let Dropbox sync the working copy

1. Install Dropbox on the new Mac
2. Wait for `~/Dropbox/Projects/report_app` to sync
3. Open that folder
4. Follow `SETUP_NEW_MAC.md`

### Option B: Clone from GitHub into Dropbox

Use this if you want the new Mac to build from GitHub first:

```bash
mkdir -p ~/Dropbox/Projects
cd ~/Dropbox/Projects
git clone git@github.com:YOUR_USERNAME/YOUR_PRIVATE_REPO.git report_app
cd report_app
```

Then follow `SETUP_NEW_MAC.md`.

## 8. Recommended Daily Workflow

On whichever Mac you are actively using:

1. wait for Dropbox to finish syncing
2. open the project
3. activate the local venv
4. work normally
5. commit and push meaningful changes to GitHub
6. let Dropbox finish syncing before switching Macs

Good checkpoint routine:

```bash
git status
git add .
git commit -m "Describe the change"
git push
```

## 9. When You Switch Macs

Before leaving Mac A:

- stop the Flask app
- let Dropbox finish syncing
- push to GitHub if the work matters

Before starting on Mac B:

- confirm Dropbox has fully synced
- pull from GitHub if needed
- recreate or verify local-only files like `.env`

## 10. Manual Recreate Items Per Machine

On each Mac, you may need to:

- create a local `.env`
- reconnect Gmail OAuth
- re-enter supplier credentials in Settings
- log into supplier websites again for Playwright sessions
- rebuild local SQLite state if you intentionally did not transfer it

## 11. Recommended First Commands On a New Mac

If Dropbox already synced the folder:

```bash
cd ~/Dropbox/Projects/report_app
python3 -m venv .venv
source .venv/bin/activate
pip install --upgrade pip
pip install -r requirements.txt
python -m playwright install chromium
cp .env.example .env
```
