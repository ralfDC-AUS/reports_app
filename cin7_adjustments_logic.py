from __future__ import annotations

import base64
import csv
import io
import json
import re
import urllib.error
import urllib.parse
import urllib.request
import uuid
from datetime import datetime
from pathlib import Path

from settings_store import load_settings

_BASE_DIR = Path(__file__).resolve().parent
_GENERATED_DIR = _BASE_DIR / "generated"
_GENERATED_DIR.mkdir(exist_ok=True)


def cin7_credentials() -> tuple[str, str]:
    settings = load_settings()
    return settings["cin7"]["api_username"], settings["cin7"]["connection_key"]


def app2_settings() -> dict[str, str]:
    settings = load_settings()
    return settings["cin7_adjustments"]


def google_sheet_context() -> dict[str, str]:
    app_settings = app2_settings()
    sheet_url = app_settings["google_sheet_url"]
    gid = app_settings["google_sheet_gid"]
    sheet_id = _extract_sheet_id(sheet_url)
    return {
        "sheet_url": sheet_url,
        "sheet_open_url": sheet_url,
        "sheet_embed_url": f"https://docs.google.com/spreadsheets/d/{sheet_id}/preview?gid={gid}",
    }


def build_preview() -> tuple[str, list[dict[str, object]], dict[str, object]]:
    app_settings = app2_settings()
    rows = _fetch_sheet_rows()
    preview_rows: list[dict[str, object]] = []
    skipped_rows = 0

    for row_number, row in enumerate(rows, start=1):
        original_qty = _cell(row, 0)
        original_code = _cell(row, 2)

        if not _clean_text(original_qty) and not _clean_text(original_code):
            continue

        clean_qty = _clean_quantity(original_qty)
        clean_code = _clean_code(original_code)
        status = "Ready" if clean_qty is not None and clean_code else "Skipped"
        if status == "Skipped":
            skipped_rows += 1

        preview_rows.append(
            {
                "row_number": row_number,
                "original_qty": _clean_text(original_qty),
                "clean_qty": clean_qty,
                "original_code": _clean_text(original_code),
                "clean_code": clean_code,
                "status": status,
            }
        )

    ready_rows = [row for row in preview_rows if row["status"] == "Ready"]
    diagnostics = {
        "total_rows": len(preview_rows),
        "ready_rows": len(ready_rows),
        "skipped_rows": skipped_rows,
        "sheet_url": app_settings["google_sheet_url"],
    }

    preview_id = _save_preview(ready_rows, diagnostics)
    return preview_id, ready_rows, diagnostics


def send_preview_to_cin7(preview_id: str) -> tuple[dict[str, object], str]:
    app_settings = app2_settings()
    api_username, connection_key = cin7_credentials()
    preview = _load_preview(preview_id)
    preview_rows: list[dict[str, object]] = preview["rows"]
    if not preview_rows:
        raise ValueError("There are no ready rows to send to Cin7.")

    branch_id, branch_label = _resolve_branch(
        api_username,
        connection_key,
        app_settings["default_branch_name"],
    )
    now = datetime.now()
    payload = [
        {
            "isApproved": True,
            "reference": now.strftime("DVDWEB%y%m%d%H%M"),
            "branchId": branch_id,
            "completedDate": now.date().isoformat(),
            "adjustmentReason": app_settings["default_adjustment_reason"],
            "source": "Cin7 Multi App",
            "lineItems": [
                {
                    "code": row["clean_code"],
                    "qty": row["clean_qty"],
                    "qtyAdjusted": row["clean_qty"],
                }
                for row in preview_rows
            ],
        }
    ]

    api_response = _cin7_request(
        "POST",
        "/v1/Adjustments",
        api_username,
        connection_key,
        payload,
    )
    log_rows = _build_log_rows(preview_rows, api_response)
    log_filename = _write_log_file(log_rows)

    success_count = sum(1 for row in log_rows if row["status"] == "Sent")
    failure_count = len(log_rows) - success_count
    result = {
        "branch_id": branch_id,
        "branch_label": branch_label,
        "adjustment_reason": app_settings["default_adjustment_reason"],
        "completed_date": now.date().isoformat(),
        "api_response": api_response,
        "log_rows": log_rows,
        "success_count": success_count,
        "failure_count": failure_count,
        "preview_rows": preview_rows,
        "preview_diagnostics": preview["diagnostics"],
    }
    return result, log_filename


def log_file_path(filename: str) -> Path:
    return _GENERATED_DIR / filename


def _extract_sheet_id(sheet_url: str) -> str:
    match = re.search(r"/spreadsheets/d/([a-zA-Z0-9-_]+)", sheet_url)
    if not match:
        raise ValueError("Could not determine the Google Sheet ID.")
    return match.group(1)


def _fetch_sheet_rows() -> list[list[str]]:
    app_settings = app2_settings()
    sheet_id = _extract_sheet_id(app_settings["google_sheet_url"])
    csv_url = f"https://docs.google.com/spreadsheets/d/{sheet_id}/export?format=csv&gid={app_settings['google_sheet_gid']}"
    with urllib.request.urlopen(csv_url) as response:
        decoded = response.read().decode("utf-8-sig", errors="replace")
    return list(csv.reader(io.StringIO(decoded)))


def _clean_quantity(value) -> float | int | None:
    text = _clean_text(value)
    match = re.search(r"(-?\d+(?:\.\d+)?)", text)
    if not match:
        return None
    number = float(match.group(1))
    adjusted = -abs(number)
    if adjusted.is_integer():
        return int(adjusted)
    return adjusted


def _clean_code(value) -> str:
    text = _clean_text(value)
    if not text:
        return ""
    if text.endswith("sp"):
        return text[:-2]
    return text


def _resolve_branch(api_username: str, connection_key: str, branch_name: str) -> tuple[int, str]:
    branches = _cin7_request("GET", "/v1/Branches?rows=250", api_username, connection_key)
    target = branch_name.strip().lower()
    choices: list[str] = []

    for branch in branches:
        labels = [
            _clean_text(branch.get("company")),
            " ".join(part for part in [_clean_text(branch.get("firstName")), _clean_text(branch.get("lastName"))] if part).strip(),
        ]
        labels = [label for label in labels if label]
        choices.extend(labels)
        if any(label.lower() == target for label in labels):
            return int(branch["id"]), labels[0]

    raise ValueError(
        f'Could not find branch "{branch_name}" in Cin7. Available branch labels seen from the API include: '
        + ", ".join(sorted(set(choice for choice in choices if choice))[:20])
    )


def _cin7_request(method: str, path: str, api_username: str, connection_key: str, payload=None):
    base_url = "https://api.cin7.com/api"
    url = f"{base_url}{path}"
    auth_value = base64.b64encode(f"{api_username}:{connection_key}".encode("utf-8")).decode("ascii")
    headers = {
        "Authorization": f"Basic {auth_value}",
        "Accept": "application/json",
    }
    body = None
    if payload is not None:
        body = json.dumps(payload).encode("utf-8")
        headers["Content-Type"] = "application/json"

    request = urllib.request.Request(url, data=body, headers=headers, method=method)
    try:
        with urllib.request.urlopen(request) as response:
            raw = response.read().decode("utf-8")
            return json.loads(raw) if raw else None
    except urllib.error.HTTPError as exc:
        error_body = exc.read().decode("utf-8", errors="replace")
        raise ValueError(f"Cin7 API returned {exc.code}: {error_body}") from exc
    except urllib.error.URLError as exc:
        raise ValueError(f"Could not reach the Cin7 API: {exc.reason}") from exc


def _save_preview(rows: list[dict[str, object]], diagnostics: dict[str, object]) -> str:
    preview_id = uuid.uuid4().hex[:10]
    path = _GENERATED_DIR / f"adjustment-preview-{preview_id}.json"
    path.write_text(json.dumps({"rows": rows, "diagnostics": diagnostics}, indent=2), encoding="utf-8")
    return preview_id


def _load_preview(preview_id: str) -> dict[str, object]:
    path = _GENERATED_DIR / f"adjustment-preview-{preview_id}.json"
    if not path.exists():
        raise ValueError("The preview session could not be found. Please load the Google Sheet again.")
    return json.loads(path.read_text(encoding="utf-8"))


def _build_log_rows(preview_rows: list[dict[str, object]], api_response) -> list[dict[str, object]]:
    success = False
    response_code = ""
    response_errors = ""

    if isinstance(api_response, list) and api_response:
        first = api_response[0]
        success = bool(first.get("success"))
        response_code = _clean_text(first.get("code") or first.get("id"))
        response_errors = "; ".join(first.get("errors", []))

    status = "Sent" if success else "Failed"
    message = response_errors or ("Adjustment created successfully." if success else "Cin7 did not confirm success.")

    log_rows = []
    for row in preview_rows:
        log_rows.append(
            {
                "row_number": row["row_number"],
                "original_qty": row["original_qty"],
                "clean_qty": row["clean_qty"],
                "original_code": row["original_code"],
                "clean_code": row["clean_code"],
                "status": status,
                "message": message,
                "cin7_reference": response_code,
            }
        )
    return log_rows


def _write_log_file(log_rows: list[dict[str, object]]) -> str:
    filename = f"cin7-adjustment-log-{uuid.uuid4().hex[:8]}.csv"
    path = _GENERATED_DIR / filename
    fieldnames = [
        "row_number",
        "original_qty",
        "clean_qty",
        "original_code",
        "clean_code",
        "status",
        "message",
        "cin7_reference",
    ]
    with path.open("w", newline="", encoding="utf-8") as handle:
        writer = csv.DictWriter(handle, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(log_rows)
    return filename


def _cell(row: list[str], index: int) -> str:
    return row[index] if len(row) > index else ""


def _clean_text(value) -> str:
    if value is None:
        return ""
    return str(value).strip()
