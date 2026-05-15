from __future__ import annotations

import socket
import urllib.parse
import urllib.request
from pathlib import Path

from cin7_adjustments_logic import _extract_sheet_id, app2_settings, cin7_credentials
from settings_store import load_settings, pp_lookup_master_path, products_sold_product_export_path, warehouse_master_path, warehouse_template_path
from supplier_download_logic import download_saved_supplier_file


def build_health_report() -> dict[str, object]:
    checks = [
        _check_file("Products Sold Product Export", products_sold_product_export_path()),
        _check_file("Warehouse Template", warehouse_template_path()),
        _check_file("Warehouse Master Product Export", warehouse_master_path()),
        _check_file("PP Code Lookup Master", pp_lookup_master_path()),
        _check_cin7_credentials(),
        _check_google_sheet_url(),
        _check_supplier_host("Windsor", "windsor"),
        _check_supplier_host("Lonbrook", "lonbrook"),
    ]
    status_rank = {"ok": 0, "warning": 1, "error": 2}
    overall = max(checks, key=lambda item: status_rank[item["status"]])["status"] if checks else "ok"
    return {"overall": overall, "checks": checks}


def _check_file(label: str, path: Path) -> dict[str, object]:
    if not path.exists():
        return {"label": label, "status": "error", "message": "Missing file", "meta": str(path.name)}
    return {"label": label, "status": "ok", "message": "File found", "meta": f"{path.name} ({path.stat().st_size:,} bytes)"}


def _check_cin7_credentials() -> dict[str, object]:
    username, key = cin7_credentials()
    if not username or not key:
        return {"label": "Cin7 API Credentials", "status": "error", "message": "Missing username or connection key", "meta": ""}
    return {"label": "Cin7 API Credentials", "status": "ok", "message": "Saved locally", "meta": f"Username: {username}"}


def _check_google_sheet_url() -> dict[str, object]:
    settings = app2_settings()
    try:
        sheet_id = _extract_sheet_id(settings["google_sheet_url"])
    except ValueError as exc:
        return {"label": "DVD Adjustments Google Sheet", "status": "error", "message": str(exc), "meta": ""}

    csv_url = f"https://docs.google.com/spreadsheets/d/{sheet_id}/export?format=csv&gid={settings['google_sheet_gid']}"
    try:
        request = urllib.request.Request(csv_url, headers={"User-Agent": "Cin7 Tool Suite Health Check"})
        with urllib.request.urlopen(request, timeout=8) as response:
            response.read(128)
    except Exception as exc:  # noqa: BLE001
        return {"label": "DVD Adjustments Google Sheet", "status": "warning", "message": f"Could not verify now: {exc}", "meta": "The saved URL is still present."}
    return {"label": "DVD Adjustments Google Sheet", "status": "ok", "message": "Reachable", "meta": f"GID {settings['google_sheet_gid']}"}


def _check_supplier_host(label: str, key: str) -> dict[str, object]:
    profile = load_settings()["supplier_download"]["profiles"][key]
    host = profile.get("host", "")
    if not host:
        return {"label": f"{label} Supplier Connection", "status": "error", "message": "Missing host", "meta": ""}
    try:
        socket.create_connection((host, int(profile.get("port") or 22)), timeout=5).close()
    except Exception as exc:  # noqa: BLE001
        return {"label": f"{label} Supplier Connection", "status": "warning", "message": f"Host check failed: {exc}", "meta": f"{profile['protocol'].upper()} {host}"}
    return {"label": f"{label} Supplier Connection", "status": "ok", "message": "Host reachable", "meta": f"{profile['protocol'].upper()} {host}"}


def test_supplier_download(key: str) -> dict[str, object]:
    result, filename, path = download_saved_supplier_file(key)
    return {
        "result": result,
        "filename": filename,
        "path": path,
    }
