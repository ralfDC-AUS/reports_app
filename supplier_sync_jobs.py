from __future__ import annotations

import json
import threading
import uuid
from copy import deepcopy
from datetime import datetime
from pathlib import Path

from dropship_orders_logic import sync_processing_orders
from supplier_orders_logic import fetch_and_store_supplier_orders


BASE_DIR = Path(__file__).resolve().parent
GENERATED_DIR = BASE_DIR / "generated"
GENERATED_DIR.mkdir(exist_ok=True)

_JOB_LOCK = threading.Lock()
_JOBS: dict[str, dict[str, object]] = {}


def start_supplier_fetch_job(flask_app, *, clear_existing: bool = False) -> str:
    return _start_job("supplier_fetch", _run_supplier_fetch_job, flask_app, {"clear_existing": clear_existing})


def start_dropship_sync_job(flask_app) -> str:
    return _start_job("dropship_sync", _run_dropship_sync_job, flask_app, {})


def job_status(job_id: str) -> dict[str, object]:
    with _JOB_LOCK:
        state = deepcopy(_JOBS.get(job_id))
    if not state:
        raise ValueError("That supplier sync job could not be found.")
    result_path = GENERATED_DIR / f"supplier-sync-result-{job_id}.json"
    if result_path.exists():
        state["has_result"] = True
    return state


def load_job_result(job_id: str) -> dict[str, object]:
    result_path = GENERATED_DIR / f"supplier-sync-result-{job_id}.json"
    if not result_path.exists():
        raise ValueError("The supplier sync result could not be found.")
    return json.loads(result_path.read_text(encoding="utf-8"))


def _start_job(job_type: str, runner, flask_app, payload: dict[str, object]) -> str:
    job_id = uuid.uuid4().hex[:10]
    with _JOB_LOCK:
        _JOBS[job_id] = {
            "job_id": job_id,
            "job_type": job_type,
            "status": "queued",
            "started_at": datetime.now().isoformat(timespec="seconds"),
            "current_label": "Queued",
            "percent": 0,
            "events": [],
            "error": "",
        }
    thread = threading.Thread(target=runner, args=(flask_app, job_id, payload), daemon=True)
    thread.start()
    return job_id


def _run_supplier_fetch_job(flask_app, job_id: str, payload: dict[str, object]) -> None:
    last_event_started_at: datetime | None = None

    def progress_callback(event: dict[str, object]) -> None:
        nonlocal last_event_started_at
        now = datetime.now()
        event_copy = dict(event)
        event_copy.setdefault("started_at", now.isoformat(timespec="seconds"))
        if last_event_started_at is not None:
            event_copy["duration_seconds"] = round((now - last_event_started_at).total_seconds(), 1)
        last_event_started_at = now
        _update_job(job_id, event_copy)

    try:
        with flask_app.app_context():
            summary = fetch_and_store_supplier_orders(
                progress_callback=progress_callback,
                clear_existing=bool(payload.get("clear_existing")),
            )
    except Exception as exc:  # noqa: BLE001
        _fail_job(job_id, str(exc))
        return

    result_payload = {"kind": "supplier_fetch", "summary": summary}
    (GENERATED_DIR / f"supplier-sync-result-{job_id}.json").write_text(json.dumps(result_payload, indent=2), encoding="utf-8")
    _complete_job(job_id)


def _run_dropship_sync_job(flask_app, job_id: str, payload: dict[str, object]) -> None:
    last_event_started_at: datetime | None = None

    def progress_callback(event: dict[str, object]) -> None:
        nonlocal last_event_started_at
        now = datetime.now()
        event_copy = dict(event)
        event_copy.setdefault("started_at", now.isoformat(timespec="seconds"))
        if last_event_started_at is not None:
            event_copy["duration_seconds"] = round((now - last_event_started_at).total_seconds(), 1)
        last_event_started_at = now
        _update_job(job_id, event_copy)

    try:
        with flask_app.app_context():
            summary = sync_processing_orders(progress_callback=progress_callback)
    except Exception as exc:  # noqa: BLE001
        _fail_job(job_id, str(exc))
        return

    result_payload = {"kind": "dropship_sync", "summary": summary}
    (GENERATED_DIR / f"supplier-sync-result-{job_id}.json").write_text(json.dumps(result_payload, indent=2), encoding="utf-8")
    _complete_job(job_id)


def _update_job(job_id: str, event: dict[str, object]) -> None:
    with _JOB_LOCK:
        state = _JOBS[job_id]
        state["status"] = "running"
        state["current_label"] = event.get("label", "Working...")
        state["percent"] = event.get("percent", 0)
        state["events"].append(event)


def _complete_job(job_id: str) -> None:
    with _JOB_LOCK:
        state = _JOBS[job_id]
        state["status"] = "completed"
        state["current_label"] = "Completed"
        state["percent"] = 100
        state["finished_at"] = datetime.now().isoformat(timespec="seconds")


def _fail_job(job_id: str, error: str) -> None:
    with _JOB_LOCK:
        state = _JOBS[job_id]
        state["status"] = "failed"
        state["error"] = error
        state["finished_at"] = datetime.now().isoformat(timespec="seconds")
