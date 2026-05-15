from __future__ import annotations

import json
from datetime import datetime
from pathlib import Path


BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "data"
DATA_DIR.mkdir(exist_ok=True)
HISTORY_PATH = DATA_DIR / "run_history.json"
MAX_RUNS = 80


def record_run(app_name: str, status: str, summary: str, details: dict | None = None, downloads: list[dict] | None = None) -> None:
    runs = load_history()
    runs.insert(
        0,
        {
            "timestamp": datetime.now().isoformat(timespec="seconds"),
            "app_name": app_name,
            "status": status,
            "summary": summary,
            "details": details or {},
            "downloads": downloads or [],
        },
    )
    HISTORY_PATH.write_text(json.dumps(runs[:MAX_RUNS], indent=2), encoding="utf-8")


def load_history(limit: int = 20) -> list[dict]:
    if not HISTORY_PATH.exists():
        return []
    try:
        runs = json.loads(HISTORY_PATH.read_text(encoding="utf-8"))
    except json.JSONDecodeError:
        return []
    return [_decorate_run(run) for run in runs[:limit]]


def recent_runs_for(app_name: str, limit: int = 5) -> list[dict]:
    return [run for run in load_history(MAX_RUNS) if run.get("app_name") == app_name][:limit]


def format_display_timestamp(value: str | None) -> str:
    if not value:
        return "—"
    try:
        timestamp = datetime.fromisoformat(value)
    except ValueError:
        return value
    return timestamp.strftime("%d %b %Y, %I:%M %p").replace(" 0", " ")


def _decorate_run(run: dict) -> dict:
    decorated = dict(run)
    decorated["display_timestamp"] = format_display_timestamp(run.get("timestamp"))
    return decorated
