from __future__ import annotations

import json
import threading
import uuid
from copy import deepcopy
from dataclasses import asdict
from datetime import datetime
from pathlib import Path

from history_store import record_run
from report_logic import build_workbook, compare_with_sample, generate_report_with_diagnostics, workbook_to_bytes


BASE_DIR = Path(__file__).resolve().parent
GENERATED_DIR = BASE_DIR / "generated"
GENERATED_DIR.mkdir(exist_ok=True)

_JOB_LOCK = threading.Lock()
_JOBS: dict[str, dict[str, object]] = {}


def start_products_sold_job(flask_app, payload: dict[str, str | None]) -> str:
    job_id = uuid.uuid4().hex[:10]
    with _JOB_LOCK:
        _JOBS[job_id] = {
            "job_id": job_id,
            "job_type": "products_sold",
            "status": "queued",
            "started_at": datetime.now().isoformat(timespec="seconds"),
            "current_label": "Queued",
            "percent": 0,
            "events": [],
            "error": "",
        }
    thread = threading.Thread(target=_run_job, args=(flask_app, job_id, payload), daemon=True)
    thread.start()
    return job_id


def job_status(job_id: str) -> dict[str, object]:
    with _JOB_LOCK:
        state = deepcopy(_JOBS.get(job_id))
    if not state:
        raise ValueError("That Products Sold job could not be found.")
    result_path = GENERATED_DIR / f"products-sold-result-{job_id}.json"
    if result_path.exists():
        state["has_result"] = True
    return state


def load_job_result(job_id: str) -> dict[str, object]:
    result_path = GENERATED_DIR / f"products-sold-result-{job_id}.json"
    if not result_path.exists():
        raise ValueError("The Products Sold result could not be found.")
    return json.loads(result_path.read_text(encoding="utf-8"))


def _run_job(flask_app, job_id: str, payload: dict[str, str | None]) -> None:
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
            with open(payload["sheet_file_path"], "rb") as sheet_file, open(payload["product_export_path"], "rb") as sheet2_file, open(
                payload["stocktake_file_path"], "rb"
            ) as stocktake_file:
                setattr(sheet_file, "filename", Path(payload["sheet_file_path"]).name)
                setattr(sheet2_file, "filename", Path(payload["product_export_path"]).name)
                setattr(stocktake_file, "filename", Path(payload["stocktake_file_path"]).name)

                report_rows, diagnostics = generate_report_with_diagnostics(
                    sheet_file,
                    sheet2_file,
                    stocktake_file,
                    progress_callback=progress_callback,
                )

            progress_callback(
                {
                    "label": "Preparing your Excel report...",
                    "detail": "Putting everything together and getting the file ready to download.",
                    "percent": 92,
                }
            )
            workbook = build_workbook(report_rows)
            file_bytes = workbook_to_bytes(workbook)
            output_name = f"products-sold-report-{uuid.uuid4().hex[:8]}.xlsx"
            output_path = GENERATED_DIR / output_name
            output_path.write_bytes(file_bytes)

            comparison = None
            sample_output_path = payload.get("sample_output_path")
            if sample_output_path:
                progress_callback(
                    {
                        "label": "Checking your sample file...",
                        "detail": "Comparing the new report against your sample workbook.",
                        "percent": 97,
                    }
                )
                with open(sample_output_path, "rb") as sample_file:
                    setattr(sample_file, "filename", Path(sample_output_path).name)
                    comparison = compare_with_sample(sample_file, report_rows)
    except Exception as exc:  # noqa: BLE001
        record_run("Products Sold", "Failed", "Report generation failed.", {"error": str(exc)})
        _fail_job(job_id, str(exc))
        return

    result_payload = {
        "download_filename": output_name,
        "report_rows": [asdict(row) for row in report_rows[:50]],
        "report_count": len(report_rows),
        "diagnostics": diagnostics,
        "comparison": _serialize_comparison(comparison),
    }
    (GENERATED_DIR / f"products-sold-result-{job_id}.json").write_text(json.dumps(result_payload, indent=2), encoding="utf-8")
    record_run(
        "Products Sold",
        "Success",
        f"Generated report with {len(report_rows)} rows.",
        diagnostics,
        [{"label": "Products Sold Report", "url": f"/products-sold/download/{output_name}"}],
    )
    _complete_job(job_id)


def _serialize_comparison(comparison):
    if comparison is None:
        return None
    serialized = dict(comparison)
    serialized["missing_from_generated"] = [asdict(row) for row in comparison["missing_from_generated"]]
    serialized["extra_in_generated"] = [asdict(row) for row in comparison["extra_in_generated"]]
    serialized["value_mismatches"] = [
        {
            "key": list(item["key"]),
            "sample": asdict(item["sample"]),
            "generated": asdict(item["generated"]),
            "differences": item["differences"],
        }
        for item in comparison["value_mismatches"]
    ]
    return serialized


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
