from __future__ import annotations

import csv
import json
import urllib.parse
import uuid
from collections import Counter
from datetime import datetime
from pathlib import Path

from cin7_adjustments_logic import cin7_credentials, _cin7_request


BASE_DIR = Path(__file__).resolve().parent
GENERATED_DIR = BASE_DIR / "generated"
GENERATED_DIR.mkdir(exist_ok=True)

DEFAULT_BRANCH_NAME = "Adultsmart Kogarah"
DEFAULT_ADJUSTMENT_REASON = "WH to Shop QTY adj"
TSV_HEADERS = ["Code", "BatchSerial", "Size", "SOH", "Quantity", "Zone", "Bin"]


def context() -> dict[str, str]:
    return {
        "default_branch_name": DEFAULT_BRANCH_NAME,
        "default_adjustment_reason": DEFAULT_ADJUSTMENT_REASON,
    }


def build_preview(scanned_text: str, zone: str) -> tuple[str, list[dict[str, object]], dict[str, object]]:
    clean_zone = _clean_text(zone)
    if not clean_zone:
        raise ValueError("Enter the zone to apply to all scanned products.")

    grouped = _group_barcodes(scanned_text)
    if not grouped:
        raise ValueError("Scan or paste at least one barcode.")

    api_username, connection_key = cin7_credentials()
    branch_id, branch_label = _resolve_branch(api_username, connection_key, DEFAULT_BRANCH_NAME)

    rows = []
    for barcode, qty in grouped.items():
        row = _lookup_barcode(api_username, connection_key, barcode, qty, branch_label, clean_zone)
        rows.append(row)

    ready_rows = [row for row in rows if row["status"] in {"Ready", "Needs Adjustment"}]
    zero_soh_rows = [row for row in ready_rows if row["needs_adjustment"]]
    missing_rows = [row for row in rows if row["status"] == "Missing Barcode"]
    diagnostics = {
        "branch_id": branch_id,
        "branch_label": branch_label,
        "zone": clean_zone,
        "total_scans": sum(grouped.values()),
        "unique_barcodes": len(grouped),
        "ready_rows": len(ready_rows),
        "zero_soh_rows": len(zero_soh_rows),
        "missing_rows": len(missing_rows),
        "problem_rows": len(rows) - len(ready_rows),
    }

    preview_id = _save_preview(rows, diagnostics)
    return preview_id, rows, diagnostics


def send_adjustments_and_build_text(preview_id: str) -> tuple[dict[str, object], str]:
    preview = _load_preview(preview_id)
    rows: list[dict[str, object]] = preview["rows"]
    diagnostics: dict[str, object] = preview["diagnostics"]
    ready_rows = [row for row in rows if row["status"] in {"Ready", "Needs Adjustment"}]
    adjustment_rows = [row for row in ready_rows if row["needs_adjustment"]]

    if not ready_rows:
        raise ValueError("There are no ready rows to turn into bin-location text.")

    api_response = None
    adjustment_success = True
    if adjustment_rows:
        payload = [
            {
                "isApproved": True,
                "reference": f"BINLOC{datetime.now().strftime('%y%m%d%H%M')}",
                "branchId": diagnostics["branch_id"],
                "completedDate": datetime.now().date().isoformat(),
                "adjustmentReason": DEFAULT_ADJUSTMENT_REASON,
                "source": "Cin7 Tool Suite",
                "lineItems": [
                    {
                        "code": row["code"],
                        "qty": row["quantity"],
                        "qtyAdjusted": row["quantity"],
                    }
                    for row in adjustment_rows
                ],
            }
        ]
        api_username, connection_key = cin7_credentials()
        api_response = _cin7_request("POST", "/v1/Adjustments", api_username, connection_key, payload)
        adjustment_success = bool(api_response and api_response[0].get("success"))
        if not adjustment_success:
            errors = "; ".join(api_response[0].get("errors", [])) if api_response else ""
            raise ValueError(f"Cin7 did not confirm the zero-SOH adjustment. {errors}".strip())

    output_rows = []
    for row in ready_rows:
        output_soh = row["stock_on_hand"] + row["quantity"] if row["needs_adjustment"] else row["stock_on_hand"]
        output_rows.append(
            {
                "Code": row["code"],
                "BatchSerial": '""',
                "Size": "",
                "SOH": f'"{_format_number(output_soh)}"',
                "Quantity": f'"{_format_number(row["quantity"])}"',
                "Zone": diagnostics["zone"],
                "Bin": "",
            }
        )

    tsv_text = _build_tsv(output_rows)
    log_filename = _write_tsv(tsv_text)
    result = {
        "rows": rows,
        "ready_rows": ready_rows,
        "missing_rows": [row for row in rows if row["status"] == "Missing Barcode"],
        "adjustment_rows": adjustment_rows,
        "adjustment_count": len(adjustment_rows),
        "adjustment_reason": DEFAULT_ADJUSTMENT_REASON,
        "api_response": api_response,
        "adjustment_success": adjustment_success,
        "diagnostics": diagnostics,
        "tsv_text": tsv_text,
    }
    return result, log_filename


def generated_file_path(filename: str) -> Path:
    return GENERATED_DIR / filename


def _group_barcodes(scanned_text: str) -> Counter:
    values = [_clean_text(line) for line in scanned_text.splitlines()]
    return Counter(value for value in values if value)


def _lookup_barcode(
    api_username: str,
    connection_key: str,
    barcode: str,
    quantity: int,
    branch_label: str,
    zone: str,
) -> dict[str, object]:
    barcode_filter = urllib.parse.quote(f"Barcode='{barcode}'", safe="")
    stock_units = _cin7_request(
        "GET",
        f"/v1/Stock?fields=Code,Barcode,BranchName,StockOnHand&where={barcode_filter}&rows=250",
        api_username,
        connection_key,
    )
    exact_units = [unit for unit in stock_units or [] if _clean_text(unit.get("barcode")) == barcode]
    if not exact_units:
        return {
            "barcode": barcode,
            "quantity": quantity,
            "zone": zone,
            "code": "",
            "stock_on_hand": 0,
            "needs_adjustment": False,
            "status": "Missing Barcode",
            "message": "No Cin7 stock record found for this barcode.",
        }

    branch_unit = next((unit for unit in exact_units if _clean_text(unit.get("branchName")) == branch_label), None)
    fallback_unit = exact_units[0]
    code = _clean_text((branch_unit or fallback_unit).get("code"))
    stock_on_hand = _to_number(branch_unit.get("stockOnHand")) if branch_unit else 0
    needs_adjustment = stock_on_hand <= 0
    return {
        "barcode": barcode,
        "quantity": quantity,
        "zone": zone,
        "code": code,
        "stock_on_hand": stock_on_hand,
        "needs_adjustment": needs_adjustment,
        "status": "Needs Adjustment" if needs_adjustment else "Ready",
        "message": "Zero SOH; adjustment will add scanned quantity." if needs_adjustment else "Ready for bin-location text.",
    }


def _resolve_branch(api_username: str, connection_key: str, branch_name: str) -> tuple[int, str]:
    branches = _cin7_request("GET", "/v1/Branches?rows=250", api_username, connection_key)
    target = branch_name.strip().lower()
    choices = []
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
        f'Could not find branch "{branch_name}" in Cin7. Available branch labels include: '
        + ", ".join(sorted(set(choices))[:20])
    )


def _build_tsv(rows: list[dict[str, object]]) -> str:
    lines = ["\t".join(TSV_HEADERS)]
    for row in rows:
        lines.append("\t".join(str(row[header]) for header in TSV_HEADERS))
    return "\n".join(lines)


def _write_tsv(tsv_text: str) -> str:
    filename = f"bin-location-text-{uuid.uuid4().hex[:8]}.txt"
    path = GENERATED_DIR / filename
    path.write_text(tsv_text, encoding="utf-8")
    return filename


def _save_preview(rows: list[dict[str, object]], diagnostics: dict[str, object]) -> str:
    preview_id = uuid.uuid4().hex[:10]
    path = GENERATED_DIR / f"bin-location-preview-{preview_id}.json"
    path.write_text(json.dumps({"rows": rows, "diagnostics": diagnostics}, indent=2), encoding="utf-8")
    return preview_id


def _load_preview(preview_id: str) -> dict[str, object]:
    path = GENERATED_DIR / f"bin-location-preview-{preview_id}.json"
    if not path.exists():
        raise ValueError("The preview session could not be found. Please scan and preview again.")
    return json.loads(path.read_text(encoding="utf-8"))


def _write_csv_log(rows: list[dict[str, object]]) -> str:
    filename = f"bin-location-log-{uuid.uuid4().hex[:8]}.csv"
    path = GENERATED_DIR / filename
    with path.open("w", newline="", encoding="utf-8") as handle:
        writer = csv.DictWriter(handle, fieldnames=["barcode", "code", "quantity", "stock_on_hand", "zone", "status", "message"])
        writer.writeheader()
        writer.writerows(rows)
    return filename


def _format_number(value) -> str:
    number = _to_number(value)
    return str(int(number)) if float(number).is_integer() else str(number)


def _to_number(value) -> float:
    if value in (None, ""):
        return 0.0
    try:
        return float(value)
    except (TypeError, ValueError):
        return 0.0


def _clean_text(value) -> str:
    if value is None:
        return ""
    return str(value).strip()
