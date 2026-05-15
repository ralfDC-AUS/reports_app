from __future__ import annotations

import json
import os
import subprocess
import sys
from datetime import datetime
from pathlib import Path
from typing import Any

from supplier_orders_models import (
    ActionLog,
    SalesOrder,
    SalesOrderLine,
    Supplier,
    SupplierAutomationConfig,
    SupplierOrderGroup,
    SupplierOrderGroupLine,
    db,
)


BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "data"
PLAYWRIGHT_SESSIONS_DIR = DATA_DIR / "playwright_sessions"
PLAYWRIGHT_LOGS_DIR = DATA_DIR / "playwright_logs"
PLAYWRIGHT_CONTROL_DIR = DATA_DIR / "playwright_control"
WORKER_SCRIPT = BASE_DIR / "supplier_automation_worker.py"
GROUP_STATUS_DRAFT = "Draft"
GROUP_STATUS_APPROVED = "Approved"
GROUP_STATUS_CART_PREPARED = "Cart Prepared"
GROUP_STATUS_ORDERED = "Ordered"
GROUP_STATUS_MANUAL_ORDERED = "Manually Ordered"
GROUP_STATUSES = [
    GROUP_STATUS_DRAFT,
    GROUP_STATUS_APPROVED,
    GROUP_STATUS_CART_PREPARED,
    GROUP_STATUS_ORDERED,
    GROUP_STATUS_MANUAL_ORDERED,
]

PLAYWRIGHT_SESSIONS_DIR.mkdir(exist_ok=True)
PLAYWRIGHT_LOGS_DIR.mkdir(exist_ok=True)
PLAYWRIGHT_CONTROL_DIR.mkdir(exist_ok=True)


def supplier_group_context(status_filter: str | None = None) -> dict[str, Any]:
    return supplier_group_context_with_search(status_filter=status_filter, search_query=None)


def supplier_group_context_with_search(status_filter: str | None = None, search_query: str | None = None) -> dict[str, Any]:
    groups_query = (
        SupplierOrderGroup.query.join(SalesOrder, SupplierOrderGroup.sales_order_id == SalesOrder.id)
        .join(Supplier, SupplierOrderGroup.supplier_id == Supplier.id)
        .order_by(SupplierOrderGroup.updated_at.desc())
    )
    if status_filter:
        groups_query = groups_query.filter(SupplierOrderGroup.status == status_filter)
    search_text = (search_query or "").strip()
    if search_text:
        like = f"%{search_text}%"
        groups_query = groups_query.filter(
            db.or_(
                SalesOrder.cin7_reference.ilike(like),
                SalesOrder.customer_name.ilike(like),
                Supplier.name.ilike(like),
            )
        )
    groups = groups_query.limit(200).all()
    for group in groups:
        _decorate_group(group)
    return {
        "groups": groups,
        "selected_status_filter": status_filter or "",
        "group_search_query": search_text,
        "group_statuses": GROUP_STATUSES,
        "status_totals": _group_status_totals(),
    }


def sync_supplier_order_groups() -> dict[str, Any]:
    matched_lines = (
        SalesOrderLine.query.join(SalesOrder)
        .filter(SalesOrderLine.match_status == "Matched")
        .filter(SalesOrderLine.matched_supplier_id.isnot(None))
        .filter(SalesOrder.is_archived.is_(False))
        .order_by(SalesOrderLine.sales_order_id.asc(), SalesOrderLine.matched_supplier_id.asc(), SalesOrderLine.id.asc())
        .all()
    )

    desired: dict[tuple[int, int], list[SalesOrderLine]] = {}
    for line in matched_lines:
        desired.setdefault((line.sales_order_id, line.matched_supplier_id), []).append(line)

    existing_groups = {
        (group.sales_order_id, group.supplier_id): group
        for group in SupplierOrderGroup.query.all()
    }

    created = 0
    updated = 0
    for key, lines in desired.items():
        group = existing_groups.get(key)
        if not group:
            group = SupplierOrderGroup(sales_order_id=key[0], supplier_id=key[1], status=GROUP_STATUS_DRAFT)
            db.session.add(group)
            db.session.flush()
            created += 1
        else:
            updated += 1

        _sync_group_lines(group, lines)

    db.session.commit()
    summary = {"group_count": len(desired), "created_groups": created, "updated_groups": updated}
    _automation_log("supplier_group_sync", "info", "Supplier order groups synced from matched sales order lines.", summary)
    return summary


def get_supplier_group_or_404(group_id: int) -> SupplierOrderGroup:
    group = SupplierOrderGroup.query.get(group_id)
    if not group:
        raise ValueError("That supplier order group could not be found.")
    _decorate_group(group)
    return group


def approve_supplier_group(group_id: int) -> dict[str, Any]:
    group = get_supplier_group_or_404(group_id)
    group.status = GROUP_STATUS_APPROVED
    db.session.commit()
    summary = {"group_id": group.id, "supplier": group.supplier.name if group.supplier else "", "reference": group.sales_order.cin7_reference if group.sales_order else ""}
    _automation_log("supplier_group_status", "info", "Supplier order group approved.", summary)
    return summary


def mark_cart_prepared(group_id: int) -> dict[str, Any]:
    group = get_supplier_group_or_404(group_id)
    group.status = GROUP_STATUS_CART_PREPARED
    db.session.commit()
    summary = {"group_id": group.id}
    _automation_log("supplier_group_status", "info", "Supplier cart prepared.", summary)
    return summary


def mark_supplier_group_ordered(group_id: int, supplier_order_reference: str, notes: str, ordered_at_text: str, manual: bool = False) -> dict[str, Any]:
    group = get_supplier_group_or_404(group_id)
    group.status = GROUP_STATUS_MANUAL_ORDERED if manual else GROUP_STATUS_ORDERED
    group.supplier_order_reference = supplier_order_reference.strip()
    group.notes = notes.strip()
    group.ordered_at = _parse_datetime_input(ordered_at_text) or datetime.now()
    db.session.commit()
    summary = {"group_id": group.id, "status": group.status, "reference": group.supplier_order_reference}
    _automation_log("supplier_group_status", "info", "Supplier group marked ordered.", summary)
    return summary


def automation_config_context() -> dict[str, Any]:
    suppliers = Supplier.query.order_by(Supplier.name.asc()).all()
    configs = {config.supplier_id: config for config in SupplierAutomationConfig.query.all()}
    return {"suppliers": suppliers, "configs": configs}


def save_supplier_automation_config(form) -> dict[str, Any]:
    supplier_id = int(form.get("supplier_id", "0") or "0")
    if not supplier_id:
        raise ValueError("Choose a supplier before saving the automation config.")
    config = SupplierAutomationConfig.query.filter_by(supplier_id=supplier_id).first()
    if not config:
        config = SupplierAutomationConfig(supplier_id=supplier_id)
        db.session.add(config)
    for field in (
        "login_url",
        "search_url",
        "search_box_selector",
        "search_submit_selector",
        "product_result_selector",
        "quantity_input_selector",
        "add_to_cart_selector",
        "cart_url",
        "proceed_to_checkout_selector",
        "ship_to_different_address_selector",
        "billing_continue_selector",
        "shipping_address_select_selector",
        "customer_name_selector",
        "shipping_firstname_selector",
        "shipping_lastname_selector",
        "address_line1_selector",
        "address_line2_selector",
        "suburb_city_selector",
        "state_selector",
        "postcode_selector",
        "phone_selector",
        "email_selector",
        "notes",
    ):
        setattr(config, field, form.get(field, "").strip())
    db.session.commit()
    summary = {"supplier_id": supplier_id, "config_id": config.id}
    _automation_log("supplier_automation_config", "info", "Supplier automation config saved.", summary)
    return summary


def launch_supplier_automation(group_id: int, action: str) -> dict[str, Any]:
    group = get_supplier_group_or_404(group_id)
    config = SupplierAutomationConfig.query.filter_by(supplier_id=group.supplier_id).first()
    if not config:
        raise ValueError("This supplier does not have an automation config yet.")
    if action in {"prepare-cart", "open-cart", "fill-customer"} and group.status not in {GROUP_STATUS_APPROVED, GROUP_STATUS_CART_PREPARED}:
        raise ValueError("Approve the supplier group before running cart preparation actions.")
    supplier_id = group.supplier_id
    session_status = get_supplier_session_status(supplier_id)
    if session_status.get("active"):
        return _queue_session_command(supplier_id, group_id, action, session_status)
    return _launch_session_worker(supplier_id, group_id, action)


def launch_supplier_config_test(config_id: int, action: str) -> dict[str, Any]:
    config = SupplierAutomationConfig.query.get(config_id)
    if not config:
        raise ValueError("That supplier automation config could not be found.")
    return _launch_worker(["config-action", action, str(config_id)])


def get_supplier_session_status(supplier_id: int | None) -> dict[str, Any]:
    if not supplier_id:
        return {"active": False, "message": "No live browser session. Start with Open Supplier Login Page."}
    status_path = _session_status_path(supplier_id)
    if not status_path.exists():
        return {"active": False, "message": "No live browser session. Start with Open Supplier Login Page."}
    try:
        status = json.loads(status_path.read_text(encoding="utf-8"))
    except Exception:  # noqa: BLE001
        return {"active": False, "message": "The saved browser session status could not be read."}
    pid = int(status.get("pid") or 0)
    active = bool(status.get("active"))
    if active and pid and not _pid_exists(pid):
        active = False
        status["active"] = False
        status["message"] = "The session is no longer running."
        status["last_updated"] = datetime.now().isoformat()
        status_path.write_text(json.dumps(status, indent=2, sort_keys=True), encoding="utf-8")
    status["active"] = active
    status.setdefault("message", "Session is open. Queue the next action from the app or close the browser when done.")
    return status


def automation_docs_context() -> dict[str, Any]:
    return {
        "install_commands": [
            "pip install -r requirements.txt",
            "playwright install chromium",
        ]
    }


def _sync_group_lines(group: SupplierOrderGroup, lines: list[SalesOrderLine]) -> None:
    existing = {line.sales_order_line_id: line for line in group.lines}
    desired_ids = {line.id for line in lines}

    for line in list(group.lines):
        if line.sales_order_line_id not in desired_ids and group.status not in {GROUP_STATUS_ORDERED, GROUP_STATUS_MANUAL_ORDERED}:
            db.session.delete(line)

    for sales_line in lines:
        group_line = existing.get(sales_line.id)
        if not group_line:
            group_line = SupplierOrderGroupLine(
                supplier_order_group_id=group.id,
                sales_order_line_id=sales_line.id,
            )
            db.session.add(group_line)
        group_line.quantity = sales_line.quantity
        group_line.supplier_sku = sales_line.matched_supplier_sku or ""
        group_line.barcode = sales_line.barcode or ""
        group_line.product_name = sales_line.product_name or ""
        product_url = ""
        if sales_line.matched_supplier_feed_item and getattr(sales_line.matched_supplier_feed_item, "product_url", ""):
            product_url = sales_line.matched_supplier_feed_item.product_url or ""
        group_line.product_url = product_url


def _decorate_group(group: SupplierOrderGroup) -> None:
    group.line_count = len(group.lines)
    group.customer_name = group.sales_order.customer_name if group.sales_order else ""
    group.reference = group.sales_order.cin7_reference if group.sales_order else ""
    group.stage = group.sales_order.stage if group.sales_order else ""
    group.shopify_external_id = group.sales_order.shopify_external_id if group.sales_order else ""
    group.customer_email = _extract_order_contact(group.sales_order, "customer_email", ("email", "customerEmail", "deliveryEmail", "billingEmail"))
    group.customer_phone = _extract_order_contact(group.sales_order, "customer_phone", ("mobile", "phone", "telephone", "customerPhone", "deliveryPhone"))
    group.delivery_address_lines = _split_delivery_address(group.sales_order.delivery_address if group.sales_order else "")
    config = SupplierAutomationConfig.query.filter_by(supplier_id=group.supplier_id).first()
    group.automation_config = config
    group.session_status = get_supplier_session_status(group.supplier_id)
    for line in group.lines:
        line.display_product_url = line.product_url or ""
        line.display_supplier_sku = line.supplier_sku or ""


def _split_delivery_address(value: str) -> dict[str, str]:
    parts = [part.strip() for part in (value or "").split(",") if part.strip()]
    return {
        "line1": parts[0] if len(parts) > 0 else "",
        "line2": parts[1] if len(parts) > 1 else "",
        "city": parts[2] if len(parts) > 2 else "",
        "state": parts[3] if len(parts) > 3 else "",
        "postcode": parts[4] if len(parts) > 4 else "",
        "country": parts[5] if len(parts) > 5 else "",
    }


def _extract_order_contact(order: SalesOrder | None, attribute_name: str, raw_keys: tuple[str, ...]) -> str:
    if not order:
        return ""
    direct_value = (getattr(order, attribute_name, "") or "").strip()
    if direct_value:
        return direct_value
    try:
        raw_order = json.loads(order.raw_json or "{}")
    except Exception:  # noqa: BLE001
        return ""
    for key in raw_keys:
        value = (raw_order.get(key) or "").strip()
        if value:
            return value
    return ""


def _launch_worker(args: list[str]) -> dict[str, Any]:
    log_file = PLAYWRIGHT_LOGS_DIR / f"{datetime.now().strftime('%Y%m%d-%H%M%S')}-{args[0]}-{args[-1]}.log"
    with log_file.open("w", encoding="utf-8") as handle:
        process = subprocess.Popen(
            [sys.executable, str(WORKER_SCRIPT), *args],
            cwd=str(BASE_DIR),
            stdout=handle,
            stderr=subprocess.STDOUT,
        )
    summary = {"pid": process.pid, "log_file": log_file.name, "action": args[1] if len(args) > 1 else args[0]}
    _automation_log("supplier_automation_launch", "info", "Launched supplier automation worker.", summary)
    return summary


def _launch_session_worker(supplier_id: int, group_id: int, action: str) -> dict[str, Any]:
    _clear_session_artifacts(supplier_id)
    log_file = PLAYWRIGHT_LOGS_DIR / f"{datetime.now().strftime('%Y%m%d-%H%M%S')}-session-{supplier_id}.log"
    with log_file.open("w", encoding="utf-8") as handle:
        process = subprocess.Popen(
            [sys.executable, str(WORKER_SCRIPT), "session-server", str(supplier_id), str(group_id), action],
            cwd=str(BASE_DIR),
            stdout=handle,
            stderr=subprocess.STDOUT,
        )
    summary = {
        "pid": process.pid,
        "log_file": log_file.name,
        "action": action,
        "mode": "started-session",
        "supplier_id": supplier_id,
        "group_id": group_id,
    }
    _automation_log("supplier_automation_launch", "info", "Started supplier automation session.", summary)
    return summary


def _queue_session_command(supplier_id: int, group_id: int, action: str, session_status: dict[str, Any] | None = None) -> dict[str, Any]:
    queue_path = _session_queue_path(supplier_id)
    command = {
        "group_id": group_id,
        "action": action,
        "queued_at": datetime.now().isoformat(),
    }
    with queue_path.open("a", encoding="utf-8") as handle:
        handle.write(json.dumps(command, sort_keys=True) + "\n")
    summary = {
        "action": action,
        "mode": "queued",
        "supplier_id": supplier_id,
        "group_id": group_id,
        "queue_file": queue_path.name,
        "pid": (session_status or {}).get("pid"),
    }
    _automation_log("supplier_automation_queue", "info", "Queued supplier automation action for the active session.", summary)
    return summary


def _session_status_path(supplier_id: int) -> Path:
    return PLAYWRIGHT_CONTROL_DIR / f"supplier-{supplier_id}-status.json"


def _session_queue_path(supplier_id: int) -> Path:
    return PLAYWRIGHT_CONTROL_DIR / f"supplier-{supplier_id}-queue.jsonl"


def _clear_session_artifacts(supplier_id: int) -> None:
    for path in (_session_status_path(supplier_id), _session_queue_path(supplier_id)):
        if path.exists():
            path.unlink()


def _pid_exists(pid: int) -> bool:
    try:
        os.kill(pid, 0)
    except OSError:
        return False
    return True


def _parse_datetime_input(value: str) -> datetime | None:
    text = (value or "").strip()
    if not text:
        return None
    for pattern in ("%Y-%m-%dT%H:%M", "%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M"):
        try:
            return datetime.strptime(text, pattern)
        except ValueError:
            continue
    return None


def _group_status_totals() -> dict[str, int]:
    counts: dict[str, int] = {}
    rows = db.session.query(SupplierOrderGroup.status, db.func.count(SupplierOrderGroup.id)).group_by(SupplierOrderGroup.status).all()
    for status, count in rows:
        counts[status or GROUP_STATUS_DRAFT] = count
    return counts


def _automation_log(action_name: str, level: str, message: str, details: dict[str, Any] | None = None) -> None:
    entry = ActionLog(
        action_name=action_name,
        level=level,
        message=message,
        details_json=json.dumps(details or {}, indent=2, sort_keys=True, default=str),
    )
    db.session.add(entry)
    db.session.commit()
