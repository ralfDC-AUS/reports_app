from __future__ import annotations

import json
import threading
import uuid
from copy import deepcopy
from datetime import datetime
from pathlib import Path

from warehouse_update_logic import send_warehouse_adjustments


BASE_DIR = Path(__file__).resolve().parent
GENERATED_DIR = BASE_DIR / "generated"
GENERATED_DIR.mkdir(exist_ok=True)

_JOB_LOCK = threading.Lock()
_JOBS: dict[str, dict[str, object]] = {}


def start_send_job(job_id: str, current_stock_file_path: str) -> str:
    send_job_id = uuid.uuid4().hex[:10]
    with _JOB_LOCK:
        _JOBS[send_job_id] = {
            "job_id": send_job_id,
            "status": "queued",
            "started_at": datetime.now().isoformat(timespec="seconds"),
            "current_label": "Queued",
            "percent": 0,
            "events": [],
            "error": "",
        }
    thread = threading.Thread(target=_run_job, args=(send_job_id, job_id, current_stock_file_path), daemon=True)
    thread.start()
    return send_job_id


def job_status(job_id: str) -> dict[str, object]:
    with _JOB_LOCK:
        state = deepcopy(_JOBS.get(job_id))
    if not state:
        raise ValueError("That warehouse send job could not be found.")
    result_path = GENERATED_DIR / f"warehouse-send-result-{job_id}.json"
    if result_path.exists():
        state["has_result"] = True
    return state


def load_job_result(job_id: str) -> dict[str, object]:
    result_path = GENERATED_DIR / f"warehouse-send-result-{job_id}.json"
    if not result_path.exists():
        raise ValueError("The warehouse send result could not be found.")
    return json.loads(result_path.read_text(encoding="utf-8"))


def _run_job(send_job_id: str, generation_job_id: str, current_stock_file_path: str) -> None:
    def progress_callback(event: dict[str, object]) -> None:
        with _JOB_LOCK:
            state = _JOBS[send_job_id]
            state["status"] = "running"
            state["current_label"] = event["label"]
            state["percent"] = event["percent"]
            state["events"].append(event)

    try:
        result, log_name = send_warehouse_adjustments(
            generation_job_id,
            current_stock_file_path,
            progress_callback=progress_callback,
        )
    except Exception as exc:  # noqa: BLE001
        with _JOB_LOCK:
            state = _JOBS[send_job_id]
            state["status"] = "failed"
            state["error"] = str(exc)
            state["finished_at"] = datetime.now().isoformat(timespec="seconds")
        return

    result_payload = {
        "send_result": result,
        "log_name": log_name,
        "generation_job_id": generation_job_id,
        "current_stock_file_path": current_stock_file_path,
    }
    (GENERATED_DIR / f"warehouse-send-result-{send_job_id}.json").write_text(json.dumps(result_payload, indent=2), encoding="utf-8")
    with _JOB_LOCK:
        state = _JOBS[send_job_id]
        state["status"] = "completed"
        state["current_label"] = "Completed"
        state["percent"] = 100
        state["finished_at"] = datetime.now().isoformat(timespec="seconds")
