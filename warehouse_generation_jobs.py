from __future__ import annotations

import io
import json
import threading
import uuid
from copy import deepcopy
from datetime import datetime
from pathlib import Path

from warehouse_update_logic import generate_warehouse_workbook


BASE_DIR = Path(__file__).resolve().parent
GENERATED_DIR = BASE_DIR / "generated"
GENERATED_DIR.mkdir(exist_ok=True)

_JOB_LOCK = threading.Lock()
_JOBS: dict[str, dict[str, object]] = {}


class UploadedBuffer(io.BytesIO):
    def __init__(self, data: bytes, filename: str):
        super().__init__(data)
        self.filename = filename


def start_generation_job(calvista_file, lonbrook_file=None, windsor_file=None, master_file=None) -> str:
    job_id = uuid.uuid4().hex[:10]
    payload = {
        "calvista_file": _capture_upload(calvista_file),
        "lonbrook_file": _capture_upload(lonbrook_file),
        "windsor_file": _capture_upload(windsor_file),
        "master_file": _capture_upload(master_file),
    }
    with _JOB_LOCK:
        _JOBS[job_id] = {
            "job_id": job_id,
            "status": "queued",
            "started_at": datetime.now().isoformat(timespec="seconds"),
            "current_label": "Queued",
            "percent": 0,
            "events": [],
            "error": "",
        }

    thread = threading.Thread(target=_run_job, args=(job_id, payload), daemon=True)
    thread.start()
    return job_id


def job_status(job_id: str) -> dict[str, object]:
    with _JOB_LOCK:
        state = deepcopy(_JOBS.get(job_id))
    if not state:
        raise ValueError("That warehouse generation job could not be found.")
    result_path = GENERATED_DIR / f"warehouse-generation-result-{job_id}.json"
    if result_path.exists():
        state["has_result"] = True
    return state


def load_generation_result(job_id: str) -> dict[str, object]:
    result_path = GENERATED_DIR / f"warehouse-generation-result-{job_id}.json"
    if not result_path.exists():
        raise ValueError("The warehouse generation result could not be found.")
    return json.loads(result_path.read_text(encoding="utf-8"))


def _run_job(job_id: str, payload: dict[str, object]) -> None:
    def progress_callback(event: dict[str, object]) -> None:
        with _JOB_LOCK:
            state = _JOBS[job_id]
            state["status"] = "running"
            state["current_label"] = event["label"]
            state["percent"] = event["percent"]
            state["events"].append(event)

    try:
        diagnostics, filename = generate_warehouse_workbook(
            _restore_upload(payload["calvista_file"]),
            _restore_upload(payload.get("lonbrook_file")),
            _restore_upload(payload.get("windsor_file")),
            _restore_upload(payload.get("master_file")),
            progress_callback=progress_callback,
        )
    except Exception as exc:  # noqa: BLE001
        with _JOB_LOCK:
            state = _JOBS[job_id]
            state["status"] = "failed"
            state["error"] = str(exc)
            state["finished_at"] = datetime.now().isoformat(timespec="seconds")
        return

    result_payload = {
        "diagnostics": diagnostics,
        "filename": filename,
    }
    (GENERATED_DIR / f"warehouse-generation-result-{job_id}.json").write_text(json.dumps(result_payload, indent=2), encoding="utf-8")
    with _JOB_LOCK:
        state = _JOBS[job_id]
        state["status"] = "completed"
        state["current_label"] = "Completed"
        state["percent"] = 100
        state["finished_at"] = datetime.now().isoformat(timespec="seconds")


def _capture_upload(file_obj):
    if not file_obj or not getattr(file_obj, "filename", ""):
        return None
    data = file_obj.read()
    if hasattr(file_obj, "seek"):
        file_obj.seek(0)
    return {"filename": file_obj.filename, "data": data}


def _restore_upload(captured):
    if not captured:
        return None
    return UploadedBuffer(captured["data"], captured["filename"])
