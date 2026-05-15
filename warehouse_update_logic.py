from __future__ import annotations

import base64
import csv
import io
import json
import re
import shutil
import time
import urllib.error
import urllib.parse
import urllib.request
import uuid
from collections import defaultdict
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook

from cin7_adjustments_logic import cin7_credentials
from settings_store import load_settings, warehouse_master_path, warehouse_template_path
from supplier_download_logic import download_saved_supplier_file


BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "data"
GENERATED_DIR = BASE_DIR / "generated"
DATA_DIR.mkdir(exist_ok=True)
GENERATED_DIR.mkdir(exist_ok=True)

FALLBACK_TEMPLATE_PATH = DATA_DIR / "WH SOH Update Template.xlsx"
FALLBACK_MASTER_PATH = DATA_DIR / "ProductExport-4-05-2026.csv"

ILLEGAL_XML_RE = re.compile(
    "[\x00-\x08\x0B\x0C\x0E-\x1F\x7F-\x9F\uFFFE\uFFFF]"
)
BIN_LOCATION_HEADERS = ["Code", "BatchSerial", "Size", "SOH", "Quantity", "Zone", "Bin"]
BIN_LOCATION_CHUNK_SIZE = 4500
CURRENT_STOCK_HEADERS = {
    "WH": "Warehouse",
    "SOHCal": "Calvista",
    "SOHCla": "Claredale",
    "SOHLonLIL": "LonandLIL",
    "SOHWin": "Windsor",
}


def warehouse_settings() -> dict[str, object]:
    return load_settings()["warehouse"]


def branch_map() -> dict[str, str]:
    return warehouse_settings()["branch_map"]


def template_path() -> Path:
    return warehouse_template_path(load_settings())


def master_path() -> Path:
    return warehouse_master_path(load_settings())


def warehouse_context() -> dict[str, object]:
    _ensure_seed_files()
    settings = warehouse_settings()
    template_file = template_path()
    master_file = master_path()
    return {
        "master_filename": master_file.name if master_file.exists() else "No master file saved",
        "template_filename": template_file.name if template_file.exists() else "No template file saved",
        "adjustment_reason": settings["adjustment_reason"],
        "branch_map": settings["branch_map"],
        "auto_supplier_names": "Lonbrook and Windsor",
    }


def generate_warehouse_workbook(calvista_file, lonbrook_file, windsor_file, master_file=None, progress_callback=None):
    total_steps = 8

    def emit(step_number: int, label: str, status: str, duration_seconds: float | None = None, detail: str | None = None):
        if progress_callback is None:
            return
        percent = int(round((step_number / total_steps) * 100)) if total_steps else 0
        progress_callback(
            {
                "step_number": step_number,
                "total_steps": total_steps,
                "label": label,
                "status": status,
                "percent": percent,
                "duration_seconds": duration_seconds,
                "detail": detail or "",
            }
        )

    _ensure_seed_files()
    if master_file and getattr(master_file, "filename", ""):
        _store_uploaded_master(master_file)

    active_template_path = template_path()
    active_master_path = master_path()
    settings = warehouse_settings()
    supplier_urls = settings["supplier_urls"]

    if not active_template_path.exists():
        raise ValueError("The warehouse template file is missing.")
    if not active_master_path.exists():
        raise ValueError("The master product export file is missing.")

    raw_sources = {}
    emit(0, "Starting warehouse generation", "running")

    started = time.perf_counter()
    raw_sources["Claredale"] = _fetch_csv_from_url("Claredale", supplier_urls["Claredale"])
    emit(1, "Getting file from Claredale", "completed", time.perf_counter() - started, f"{max(len(raw_sources['Claredale']) - 1, 0)} rows")

    started = time.perf_counter()
    raw_sources["Fleshlight"] = _fetch_csv_from_url("Fleshlight", supplier_urls["Fleshlight"])
    emit(2, "Getting file from Fleshlight", "completed", time.perf_counter() - started, f"{max(len(raw_sources['Fleshlight']) - 1, 0)} rows")

    started = time.perf_counter()
    raw_sources["Love in Leather"] = _fetch_csv_from_url("Love in Leather", supplier_urls["Love in Leather"])
    emit(3, "Getting file from Love in Leather", "completed", time.perf_counter() - started, f"{max(len(raw_sources['Love in Leather']) - 1, 0)} rows")

    source_origins = {
        "Claredale": "URL",
        "Fleshlight": "URL",
        "Love in Leather": "URL",
        "Calvista": "Upload",
        "Lonbrook": "Upload" if lonbrook_file and getattr(lonbrook_file, "filename", "") else "SFTP",
        "Windsor": "Upload" if windsor_file and getattr(windsor_file, "filename", "") else "FTP",
    }

    started = time.perf_counter()
    raw_sources["Calvista"] = _read_csv_upload(calvista_file)
    emit(4, "Reading Calvista upload", "completed", time.perf_counter() - started, f"{max(len(raw_sources['Calvista']) - 1, 0)} rows")

    started = time.perf_counter()
    raw_sources["Lonbrook"] = _read_csv_upload(lonbrook_file) if lonbrook_file and getattr(lonbrook_file, "filename", "") else _download_supplier_csv("lonbrook")
    emit(5, f"Getting Lonbrook file from {source_origins['Lonbrook']}", "completed", time.perf_counter() - started, f"{max(len(raw_sources['Lonbrook']) - 1, 0)} rows")

    started = time.perf_counter()
    raw_sources["Windsor"] = _read_csv_upload(windsor_file) if windsor_file and getattr(windsor_file, "filename", "") else _download_supplier_csv("windsor")
    emit(6, f"Getting Windsor file from {source_origins['Windsor']}", "completed", time.perf_counter() - started, f"{max(len(raw_sources['Windsor']) - 1, 0)} rows")

    started = time.perf_counter()
    raw_sources, skipped_row_counts = _sanitize_raw_sources(raw_sources)
    emit(7, "Cleaning source rows", "completed", time.perf_counter() - started)
    zero_row_auto_sources = [
        name
        for name in ("Lonbrook", "Windsor")
        if source_origins[name] in {"FTP", "SFTP"} and max(len(raw_sources.get(name, [])) - 1, 0) == 0
    ]
    if zero_row_auto_sources:
        raise ValueError(
            "The automatic supplier download returned zero usable rows for "
            + ", ".join(zero_row_auto_sources)
            + ". Upload an override file or test the supplier connection before generating."
        )

    clean_sources = {
        "Calvista Clean": _transform_to_lookup_rows(raw_sources["Calvista"], 3, 2),
        "Claredale Clean": _transform_claredale(raw_sources["Claredale"]),
        "Fleshlight Clean": _transform_to_lookup_rows(raw_sources["Fleshlight"], 6, 9),
        "Lonbrook Clean": _transform_to_lookup_rows(raw_sources["Lonbrook"], 6, 3),
        "love in leather clean": _transform_to_lookup_rows(raw_sources["Love in Leather"], 2, 5),
        "Windsor Clean": _transform_to_lookup_rows(raw_sources["Windsor"], 23, 16),
    }

    master_rows = _load_master_rows()
    started = time.perf_counter()
    cin7_rows, branch_rows, bin_location_rows = _build_cin7_and_branch_rows(master_rows, clean_sources)

    workbook = load_workbook(active_template_path)
    for sheet_name, rows in raw_sources.items():
        _replace_sheet_rows(workbook[sheet_name], rows)
    for sheet_name, rows in clean_sources.items():
        _replace_sheet_rows(workbook[sheet_name], rows)
    _replace_sheet_rows(workbook["Cin7"], cin7_rows)
    for sheet_name, rows in branch_rows.items():
        _replace_sheet_rows(workbook[sheet_name], rows)
    _update_dashboard(workbook, cin7_rows, branch_rows)

    date_string = datetime.now().strftime("%Y-%d-%m")
    filename = f"{date_string} SOH Update.xlsx"
    output_path = GENERATED_DIR / filename
    workbook.save(output_path)
    emit(8, "Building workbook and branch sheets", "completed", time.perf_counter() - started, filename)

    job_id = uuid.uuid4().hex[:10]
    job_payload = {
        "output_filename": filename,
        "branch_rows": branch_rows,
        "bin_location_rows": bin_location_rows,
        "master_filename": active_master_path.name,
    }
    (GENERATED_DIR / f"warehouse-job-{job_id}.json").write_text(json.dumps(job_payload, indent=2), encoding="utf-8")

    bin_text_chunks = _write_bin_location_chunks(bin_location_rows, "warehouse-bin-location-text-preview")

    diagnostics = {
        "source_counts": {name: max(len(rows) - 1, 0) for name, rows in raw_sources.items()},
        "clean_counts": {name: max(len(rows) - 1, 0) for name, rows in clean_sources.items()},
        "branch_counts": {name: max(len(rows) - 1, 0) for name, rows in branch_rows.items()},
        "master_rows": max(len(master_rows) - 1, 0),
        "skipped_row_counts": skipped_row_counts,
        "source_origins": source_origins,
        "job_id": job_id,
        "output_filename": filename,
        "bin_location_row_count": max(len(bin_location_rows), 0),
        "bin_text_chunks": bin_text_chunks,
    }
    return diagnostics, filename


def send_warehouse_adjustments(job_id: str, current_stock_file_path: str, progress_callback=None):
    payload = json.loads((GENERATED_DIR / f"warehouse-job-{job_id}.json").read_text(encoding="utf-8"))
    plan = build_warehouse_adjustment_preview(job_id, current_stock_file_path)

    results = []
    log_rows = plan["log_rows"]
    branch_lookup = _resolve_branches()
    settings = warehouse_settings()
    total_steps = max(len(plan["branch_plans"]), 1) + 1
    step_number = 1

    if progress_callback:
        progress_callback(
            {
                "step_number": step_number,
                "label": "Preparing adjustment batches...",
                "detail": f"{plan['summary']['total_pending_lines']} row changes ready to send.",
                "percent": 8,
            }
        )
    step_number += 1

    for branch_plan in plan["branch_plans"]:
        sheet_name = branch_plan["sheet_name"]
        branch_name = branch_plan["branch_name"]
        line_items = branch_plan["line_items"]
        if progress_callback:
            progress_callback(
                {
                    "step_number": step_number,
                    "label": f"Processing {branch_name}...",
                    "detail": f"{branch_plan['adjusted_rows']} row changes queued from {sheet_name}.",
                    "percent": min(12 + int((step_number / total_steps) * 84), 96),
                }
            )
        if branch_plan["status"] in {"No rows", "No changes"}:
            results.append(
                {
                    "sheet_name": sheet_name,
                    "branch_name": branch_name,
                    "target_rows": branch_plan["target_rows"],
                    "adjusted_rows": branch_plan["adjusted_rows"],
                    "status": branch_plan["status"],
                }
            )
            step_number += 1
            continue

        response = _cin7_request(
            "POST",
            "/v1/Adjustments",
            [
                {
                    "isApproved": True,
                    "reference": f"WH{datetime.now().strftime('%m%d%H%M')}",
                    "branchId": branch_lookup[branch_name],
                    "completedDate": datetime.now().date().isoformat(),
                    "adjustmentReason": settings["adjustment_reason"],
                    "source": "Cin7 Tool Suite",
                    "lineItems": line_items,
                }
            ],
        )
        success = bool(response and response[0].get("success"))
        results.append(
            {
                "sheet_name": sheet_name,
                "branch_name": branch_name,
                "target_rows": branch_plan["target_rows"],
                "adjusted_rows": branch_plan["adjusted_rows"],
                "status": "Sent" if success else "Failed",
            }
        )
        for row in log_rows:
            if row["sheet_name"] == sheet_name and row["status"] == "Pending":
                row["status"] = "Sent" if success else "Failed"
                row["message"] = "Adjustment sent to Cin7." if success else "Cin7 did not confirm success."
        step_number += 1

    log_name = f"warehouse-adjustment-log-{uuid.uuid4().hex[:8]}.csv"
    log_path = GENERATED_DIR / log_name
    with log_path.open("w", newline="", encoding="utf-8") as handle:
        writer = csv.DictWriter(handle, fieldnames=["sheet_name", "branch_name", "code", "target_count", "current_stock", "delta", "status", "message"])
        writer.writeheader()
        writer.writerows(log_rows)

    bin_text_chunks = _write_bin_location_chunks(payload.get("bin_location_rows", []), "warehouse-bin-location-text")

    return {
        "branch_results": results,
        "log_rows": log_rows,
        "bin_location_row_count": max(len(payload.get("bin_location_rows", [])), 0),
        "bin_text_chunks": bin_text_chunks,
    }, log_name


def build_warehouse_adjustment_preview(job_id: str, current_stock_file_path: str):
    payload = json.loads((GENERATED_DIR / f"warehouse-job-{job_id}.json").read_text(encoding="utf-8"))
    branch_rows = payload["branch_rows"]
    branch_mapping = branch_map()
    current_stock_lookup = _parse_current_stock_file(Path(current_stock_file_path))
    results = []
    log_rows = []
    branch_plans = []

    total_pending_lines = 0
    total_target_rows = 0
    total_abs_delta = 0.0

    for sheet_name, branch_name in branch_mapping.items():
        rows = branch_rows.get(sheet_name, [])
        if len(rows) <= 1:
            summary = {"sheet_name": sheet_name, "branch_name": branch_name, "target_rows": 0, "adjusted_rows": 0, "status": "No rows", "total_abs_delta": 0}
            results.append(summary)
            branch_plans.append({**summary, "line_items": []})
            continue

        line_items = []
        branch_abs_delta = 0.0
        for row in rows[1:]:
            code = _clean_text(_cell(row, 0))
            target_count = _to_number(_cell(row, 1))
            current_stock = _current_stock_from_lookup(current_stock_lookup, sheet_name, code)
            delta = target_count - current_stock
            status = "Skipped"
            message = "No change required."
            if delta != 0:
                line_items.append({"code": code, "qty": delta, "qtyAdjusted": delta})
                status = "Pending"
                message = f"Delta {delta} queued."
                branch_abs_delta += abs(delta)
            log_rows.append(
                {
                    "sheet_name": sheet_name,
                    "branch_name": branch_name,
                    "code": code,
                    "target_count": target_count,
                    "current_stock": current_stock,
                    "delta": delta,
                    "status": status,
                    "message": message,
                }
            )

        target_rows = len(rows) - 1
        adjusted_rows = len(line_items)
        status = "Pending" if line_items else "No changes"
        summary = {
            "sheet_name": sheet_name,
            "branch_name": branch_name,
            "target_rows": target_rows,
            "adjusted_rows": adjusted_rows,
            "status": status,
            "total_abs_delta": _format_number(branch_abs_delta),
        }
        results.append(summary)
        branch_plans.append({**summary, "line_items": line_items})
        total_target_rows += target_rows
        total_pending_lines += adjusted_rows
        total_abs_delta += branch_abs_delta

    return {
        "branch_results": results,
        "branch_plans": branch_plans,
        "log_rows": log_rows,
        "current_stock_file_name": Path(current_stock_file_path).name,
        "current_stock_file_path": str(current_stock_file_path),
        "summary": {
            "branches_with_changes": sum(1 for row in results if row["adjusted_rows"] > 0),
            "total_target_rows": total_target_rows,
            "total_pending_lines": total_pending_lines,
            "total_abs_delta": _format_number(total_abs_delta),
        },
    }


def generated_file_path(filename: str) -> Path:
    return GENERATED_DIR / filename


def _ensure_seed_files() -> None:
    active_template_path = template_path()
    active_master_path = master_path()
    if not active_template_path.exists() and FALLBACK_TEMPLATE_PATH.exists():
        shutil.copy2(FALLBACK_TEMPLATE_PATH, active_template_path)
    if not active_master_path.exists() and FALLBACK_MASTER_PATH.exists():
        shutil.copy2(FALLBACK_MASTER_PATH, active_master_path)


def _store_uploaded_master(file_obj) -> None:
    data = file_obj.read()
    if hasattr(file_obj, "seek"):
        file_obj.seek(0)
    master_path().write_bytes(data)


def _fetch_csv_from_url(source_name: str, url: str) -> list[list[str]]:
    request = urllib.request.Request(
        url,
        headers={
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/136.0 Safari/537.36",
            "Accept": "text/csv,application/csv,text/plain,*/*",
            "Accept-Language": "en-AU,en;q=0.9",
            "Cache-Control": "no-cache",
            "Pragma": "no-cache",
        },
    )
    try:
        with urllib.request.urlopen(request) as response:
            content = response.read().decode("utf-8-sig", errors="replace")
    except urllib.error.HTTPError as exc:
        raise ValueError(f"{source_name} download failed with HTTP {exc.code}. The supplier may be blocking automated requests from this machine.") from exc
    except urllib.error.URLError as exc:
        raise ValueError(f"{source_name} download failed: {exc.reason}") from exc
    return list(csv.reader(io.StringIO(content)))


def _read_csv_upload(file_obj) -> list[list[str]]:
    content = file_obj.read().decode("utf-8-sig", errors="replace")
    if hasattr(file_obj, "seek"):
        file_obj.seek(0)
    return list(csv.reader(io.StringIO(content)))


def _download_supplier_csv(supplier_key: str) -> list[list[str]]:
    try:
        _result, _filename, file_path = download_saved_supplier_file(supplier_key)
    except Exception as exc:
        label = supplier_key.title()
        raise ValueError(f"{label} supplier download failed: {exc}") from exc
    content = file_path.read_text(encoding="utf-8-sig", errors="replace")
    return list(csv.reader(io.StringIO(content)))


def _load_master_rows() -> list[list[object]]:
    rows = [["Code", "Barcode", "Cost", "Count"]]
    with master_path().open(newline="", encoding="utf-8-sig") as handle:
        reader = csv.DictReader(handle)
        for item in reader:
            rows.append(
                [
                    _clean_text(item.get("Code")),
                    _clean_text(item.get("Barcode")),
                    _to_number(item.get("Cost AUD Excl")),
                    0,
                ]
            )
    return rows


def _transform_to_lookup_rows(rows: list[list[str]], key_index: int, qty_index: int) -> list[list[object]]:
    return _aggregate_lookup_rows(rows, key_index, qty_index)


def _transform_claredale(rows: list[list[str]]) -> list[list[object]]:
    lookup = {}
    for row in rows:
        key = _clean_text(_cell(row, 2))
        if not key or key.lower() == "barcode":
            continue
        lookup[key] = 4
    return [["Code", "QTY"]] + [[key, qty] for key, qty in sorted(lookup.items())]


def _aggregate_lookup_rows(rows: list[list[str]], key_index: int, qty_index: int) -> list[list[object]]:
    lookup = defaultdict(float)
    for row in rows:
        key = _clean_text(_cell(row, key_index))
        if not key or key.lower() in {"barcode", "code", "sku"}:
            continue
        lookup[key] += _to_number(_cell(row, qty_index))
    return [["Code", "QTY"]] + [[key, qty] for key, qty in sorted(lookup.items())]


def _build_cin7_and_branch_rows(master_rows: list[list[object]], clean_sources: dict[str, list[list[object]]]):
    supplier_maps = {
        name: {
            _normalize_barcode(row[0]): _to_number(row[1])
            for row in rows[1:]
            if _clean_text(row[0])
        }
        for name, rows in clean_sources.items()
    }
    cin7_rows = [["Code", "Barcode", "Cost", "Count", "Calvista", "Claredale", "Fleshlight", "Lonbrook", "Love in Leather", "Windsor"]]

    for code, barcode, cost, _count in master_rows[1:]:
        normalized_barcode = _normalize_barcode(barcode)
        calvista = supplier_maps["Calvista Clean"].get(normalized_barcode, 0)
        claredale = supplier_maps["Claredale Clean"].get(normalized_barcode, 0)
        fleshlight = supplier_maps["Fleshlight Clean"].get(normalized_barcode, 0)
        lonbrook = supplier_maps["Lonbrook Clean"].get(normalized_barcode, 0)
        love_in_leather = supplier_maps["love in leather clean"].get(normalized_barcode, 0)
        windsor = supplier_maps["Windsor Clean"].get(normalized_barcode, 0)
        total_count = calvista + claredale + fleshlight + lonbrook + love_in_leather + windsor
        cin7_rows.append([code, barcode, cost, total_count, calvista, claredale, fleshlight, lonbrook, love_in_leather, windsor])

    branch_rows = {
        "WH": [["Code", "Count"]],
        "SOHCal": [["Code", "Count"]],
        "SOHCla": [["Code", "Count"]],
        "SOHLonLIL": [["Code", "Count"]],
        "SOHWin": [["Code", "Count"]],
    }
    bin_location_rows = []
    for row in cin7_rows[1:]:
        code, _barcode, cost, _total, calvista, claredale, fleshlight, lonbrook, love_in_leather, windsor = row
        if not code or _to_number(cost) < 20:
            continue
        combined_wh = calvista + claredale + fleshlight + lonbrook + love_in_leather + windsor
        lon_lil = lonbrook + love_in_leather

        if combined_wh >= 4:
            branch_rows["WH"].append([code, combined_wh])
            for source_name, qty in [
                ("Calvista", calvista),
                ("Claredale", claredale),
                ("Fleshlight", fleshlight),
                ("Lonbrook", lonbrook),
                ("Love in Leather", love_in_leather),
                ("Windsor", windsor),
            ]:
                qty = _to_number(qty)
                if qty > 0:
                    bin_location_rows.append(
                        {
                            "code": code,
                            "soh": combined_wh,
                            "quantity": qty,
                            "zone": source_name,
                        }
                    )
        if calvista >= 4:
            branch_rows["SOHCal"].append([code, calvista])
        if claredale >= 4:
            branch_rows["SOHCla"].append([code, claredale])
        if lon_lil >= 4:
            branch_rows["SOHLonLIL"].append([code, lon_lil])
        if windsor >= 4:
            branch_rows["SOHWin"].append([code, windsor])

    return cin7_rows, branch_rows, bin_location_rows


def _build_bin_location_text(rows: list[dict[str, object]]) -> str:
    lines = ["\t".join(BIN_LOCATION_HEADERS)]
    for row in rows:
        lines.append(
            "\t".join(
                [
                    _clean_text(row.get("code")),
                    '""',
                    "",
                    f'"{_format_number(row.get("soh"))}"',
                    f'"{_format_number(row.get("quantity"))}"',
                    _clean_text(row.get("zone")),
                    "",
                ]
            )
        )
    return "\n".join(lines)


def _write_bin_location_chunks(rows: list[dict[str, object]], filename_prefix: str) -> list[dict[str, object]]:
    if not rows:
        filename = f"{filename_prefix}-{uuid.uuid4().hex[:8]}-part-1.txt"
        text = _build_bin_location_text([])
        (GENERATED_DIR / filename).write_text(text, encoding="utf-8")
        return [{"filename": filename, "text": text, "row_count": 0, "part": 1}]

    chunks: list[dict[str, object]] = []
    for index, start in enumerate(range(0, len(rows), BIN_LOCATION_CHUNK_SIZE), start=1):
        chunk_rows = rows[start : start + BIN_LOCATION_CHUNK_SIZE]
        text = _build_bin_location_text(chunk_rows)
        filename = f"{filename_prefix}-{uuid.uuid4().hex[:8]}-part-{index}.txt"
        (GENERATED_DIR / filename).write_text(text, encoding="utf-8")
        chunks.append(
            {
                "filename": filename,
                "text": text,
                "row_count": len(chunk_rows),
                "part": index,
            }
        )
    return chunks


def _replace_sheet_rows(sheet, rows: list[list[object]]) -> None:
    sheet.delete_rows(1, sheet.max_row or 1)
    for row in rows:
        sheet.append(row)


def _sanitize_raw_sources(raw_sources: dict[str, list[list[str]]]) -> tuple[dict[str, list[list[object]]], dict[str, int]]:
    cleaned_sources: dict[str, list[list[object]]] = {}
    skipped_counts: dict[str, int] = {}
    for source_name, rows in raw_sources.items():
        cleaned_rows = []
        skipped = 0
        for row in rows:
            safe_row = []
            bad_row = False
            for value in row:
                text = value if isinstance(value, str) else value
                if isinstance(text, str):
                    text = _sanitize_cell_text(text)
                if isinstance(text, str) and len(text) > 32000:
                    bad_row = True
                    break
                safe_row.append(text)
            if bad_row:
                skipped += 1
                continue
            cleaned_rows.append(safe_row)
        cleaned_sources[source_name] = cleaned_rows
        skipped_counts[source_name] = skipped
    return cleaned_sources, skipped_counts


def _sanitize_cell_text(text: str) -> str:
    cleaned = text.replace("\r\n", "\n").replace("\r", "\n")
    cleaned = ILLEGAL_XML_RE.sub("", cleaned)
    return cleaned


def _update_dashboard(workbook, cin7_rows, branch_rows) -> None:
    if "Dashboard" not in workbook.sheetnames:
        return
    ws = workbook["Dashboard"]
    ws["B2"] = datetime.now()

    total_skus = max(len(cin7_rows) - 1, 0)
    total_valid_wh = max(len(branch_rows["WH"]) - 1, 0)

    supplier_totals = {
        "Calvista": sum(_to_number(row[4]) for row in cin7_rows[1:]),
        "Claredale": sum(_to_number(row[5]) for row in cin7_rows[1:]),
        "Fleshlight": sum(_to_number(row[6]) for row in cin7_rows[1:]),
        "Lonbrook": sum(_to_number(row[7]) for row in cin7_rows[1:]),
        "Love in Leather": sum(_to_number(row[8]) for row in cin7_rows[1:]),
        "Windsor": sum(_to_number(row[9]) for row in cin7_rows[1:]),
    }

    empty_codes = sum(1 for row in cin7_rows[1:] if not _clean_text(row[0]))
    zero_total_stock_skus = sum(1 for row in branch_rows["WH"][1:] if _to_number(row[1]) == 0)

    ws["B3"] = total_skus
    ws["B4"] = total_valid_wh
    ws["B7"] = supplier_totals["Calvista"]
    ws["B8"] = supplier_totals["Claredale"]
    ws["B9"] = supplier_totals["Fleshlight"]
    ws["B10"] = supplier_totals["Lonbrook"]
    ws["B11"] = supplier_totals["Love in Leather"]
    ws["B12"] = supplier_totals["Windsor"]
    ws["E7"] = empty_codes
    ws["E8"] = zero_total_stock_skus
    ws["E9"] = "⚠️ CHECK" if supplier_totals["Calvista"] == 0 else "OK"
    ws["G9"] = "⚠️ CHECK" if supplier_totals["Lonbrook"] == 0 else "OK"
    ws["E10"] = "⚠️ CHECK" if supplier_totals["Claredale"] == 0 else "OK"
    ws["G10"] = "⚠️ CHECK" if supplier_totals["Love in Leather"] == 0 else "OK"
    ws["E11"] = "⚠️ CHECK" if supplier_totals["Fleshlight"] == 0 else "OK"
    ws["G11"] = "⚠️ CHECK" if supplier_totals["Windsor"] == 0 else "OK"

    total_stock = sum(supplier_totals.values())
    distribution_rows = [
        ("Calvista", supplier_totals["Calvista"]),
        ("Claredale", supplier_totals["Claredale"]),
        ("Fleshlight", supplier_totals["Fleshlight"]),
        ("Lonbrook", supplier_totals["Lonbrook"]),
        ("Love in Leather", supplier_totals["Love in Leather"]),
        ("Windsor", supplier_totals["Windsor"]),
    ]
    for index, (name, total) in enumerate(distribution_rows, start=16):
        ws[f"D{index}"] = name
        ws[f"E{index}"] = (total / total_stock) if total_stock else 0
        ws[f"E{index}"].number_format = "0.00%"

    top_rows = sorted(branch_rows["WH"][1:], key=lambda row: (_to_number(row[1]), _clean_text(row[0])), reverse=True)[:1000]
    # Clear the existing Top Stock SKUs block before writing fresh values.
    for row in range(16, 1016):
        ws[f"A{row}"] = None
        ws[f"B{row}"] = None
    for offset, row in enumerate(top_rows, start=16):
        ws[f"A{offset}"] = _clean_text(row[0])
        ws[f"B{offset}"] = _to_number(row[1])


def _resolve_branches() -> dict[str, int]:
    branch_mapping = branch_map()
    branches = _cin7_request("GET", "/v1/Branches?rows=250")
    resolved = {}
    for branch in branches:
        labels = [
            _clean_text(branch.get("company")),
            " ".join(part for part in [_clean_text(branch.get("firstName")), _clean_text(branch.get("lastName"))] if part).strip(),
        ]
        for target in branch_mapping.values():
            if target in labels:
                resolved[target] = int(branch["id"])
    missing = [name for name in branch_mapping.values() if name not in resolved]
    if missing:
        raise ValueError(f"Could not resolve these Cin7 branches: {', '.join(missing)}")
    return resolved


def save_current_stock_file(file_obj, job_id: str) -> Path:
    filename = Path(getattr(file_obj, "filename", "") or "").name
    if not filename:
        raise ValueError("Upload the current Cin7 Stock File before reviewing or sending the Warehouse adjustments.")
    suffix = Path(filename).suffix.lower() or ".csv"
    output_path = GENERATED_DIR / f"warehouse-current-stock-{job_id}{suffix}"
    data = file_obj.read()
    if hasattr(file_obj, "seek"):
        file_obj.seek(0)
    output_path.write_bytes(data)
    return output_path


def _parse_current_stock_file(path: Path) -> dict[str, dict[str, float]]:
    suffix = path.suffix.lower()
    if suffix == ".csv":
        return _parse_current_stock_csv(path)
    return _parse_current_stock_workbook(path)


def _parse_current_stock_csv(path: Path) -> dict[str, dict[str, float]]:
    with path.open("r", encoding="utf-8-sig", errors="replace", newline="") as handle:
        reader = csv.reader(handle)
        rows = list(reader)
    if not rows:
        raise ValueError("The uploaded current Cin7 Stock File is empty.")
    header = rows[0]
    indices = _validate_current_stock_header(header)
    lookup = {key: {} for key in CURRENT_STOCK_HEADERS}
    for row in rows[1:]:
        code = _clean_text(_cell(row, 0))
        if not code or code == "Code":
            continue
        for key, idx in indices.items():
            lookup[key][code] = _to_number(_cell(row, idx))
    return lookup


def _parse_current_stock_workbook(path: Path) -> dict[str, dict[str, float]]:
    workbook = load_workbook(path, data_only=True)
    sheet = workbook[workbook.sheetnames[0]]
    header_row = next(sheet.iter_rows(min_row=1, max_row=1, values_only=True), None)
    if not header_row:
        raise ValueError("The uploaded current Cin7 Stock File is empty.")
    header = ["" if value is None else str(value).strip() for value in header_row]
    indices = _validate_current_stock_header(header)
    lookup = {key: {} for key in CURRENT_STOCK_HEADERS}
    for row in sheet.iter_rows(min_row=2, values_only=True):
        row_values = list(row)
        code = _clean_text(_cell(row_values, 0))
        if not code or code == "Code":
            continue
        for key, idx in indices.items():
            lookup[key][code] = _to_number(_cell(row_values, idx))
    return lookup


def _validate_current_stock_header(header: list[str]) -> dict[str, int]:
    if len(header) < 21:
        raise ValueError("The current Cin7 Stock File does not have enough columns. Please upload the Export Stock file from Cin7 Products.")
    if _clean_text(_cell(header, 0)).lower() != "code":
        raise ValueError("The current Cin7 Stock File must have Code in column A.")
    indices = {}
    for key, expected in CURRENT_STOCK_HEADERS.items():
        try:
            indices[key] = next(index for index, value in enumerate(header) if _clean_text(value).lower() == expected.lower())
        except StopIteration as exc:
            raise ValueError(f"The current Cin7 Stock File is missing the {expected} column needed for {key}.") from exc
    return indices


def _current_stock_from_lookup(lookup: dict[str, dict[str, float]], sheet_name: str, code: str) -> float:
    return _to_number(lookup.get(sheet_name, {}).get(code, 0))


def _fetch_current_branch_stock(code: str, branch_name: str, cache: dict[tuple[str, str], float]) -> float:
    cache_key = (code, branch_name)
    if cache_key in cache:
        return cache[cache_key]

    stock_units = []
    code_filter = urllib.parse.quote(f"Code='{code}'", safe="")
    try:
        stock_units = _cin7_request("GET", f"/v1/Stock?fields=Code,Barcode,BranchName,StockOnHand&where={code_filter}&rows=250")
    except Exception:
        stock_units = []
    for unit in stock_units or []:
        if _clean_text(unit.get("branchName")) == branch_name and _clean_text(unit.get("code")) == code:
            cache[cache_key] = _to_number(unit.get("stockOnHand"))
            return cache[cache_key]

    cache[cache_key] = 0.0
    return 0.0


def _cin7_request(method: str, path: str, payload=None):
    base_url = "https://api.cin7.com/api"
    api_username, connection_key = cin7_credentials()
    auth_value = base64.b64encode(f"{api_username}:{connection_key}".encode("utf-8")).decode("ascii")
    headers = {"Authorization": f"Basic {auth_value}", "Accept": "application/json"}
    body = None
    if payload is not None:
        body = json.dumps(payload).encode("utf-8")
        headers["Content-Type"] = "application/json"
    request = urllib.request.Request(f"{base_url}{path}", data=body, headers=headers, method=method)
    try:
        with urllib.request.urlopen(request) as response:
            raw = response.read().decode("utf-8")
            return json.loads(raw) if raw else None
    except urllib.error.HTTPError as exc:
        raise ValueError(f"Cin7 API returned {exc.code}: {exc.read().decode('utf-8', errors='replace')}") from exc
    except urllib.error.URLError as exc:
        raise ValueError(f"Could not reach the Cin7 API: {exc.reason}") from exc


def _cell(row: list[object], index: int):
    return row[index] if len(row) > index else ""


def _clean_text(value) -> str:
    if value is None:
        return ""
    return str(value).strip()


def _to_number(value) -> float:
    if value in (None, "", '""'):
        return 0.0
    try:
        return float(str(value).replace(",", "").strip())
    except ValueError:
        return 0.0


def _format_number(value) -> str:
    number = _to_number(value)
    return str(int(number)) if number.is_integer() else str(number)


def _normalize_barcode(value) -> str:
    text = _clean_text(value)
    if not text:
        return ""
    if text.endswith(".0"):
        text = text[:-2]
    if text.isdigit():
        stripped = text.lstrip("0")
        return stripped or "0"
    return text
