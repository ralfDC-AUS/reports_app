from __future__ import annotations

import base64
import json
from email.mime.text import MIMEText
import urllib.error
import urllib.parse
import urllib.request
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook

from history_store import format_display_timestamp
from settings_store import load_settings
from supplier_orders_models import SalesOrder, SupplierOrderGroup


BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "data"
DATA_DIR.mkdir(exist_ok=True)
SNAPSHOT_PATH = DATA_DIR / "dropship_orders_snapshot.json"
LOG_PATH = DATA_DIR / "dropship_orders_log.json"
GMAIL_TOKEN_PATH = DATA_DIR / "gmail_token.json"
GMAIL_OAUTH_STATE_PATH = DATA_DIR / "gmail_oauth_state.json"
GENERATED_DIR = BASE_DIR / "generated"
GMAIL_SCOPES = [
    "https://www.googleapis.com/auth/gmail.compose",
    "https://www.googleapis.com/auth/gmail.send",
]


def dropship_context() -> dict[str, object]:
    settings = load_settings()["dropship_orders"]
    snapshot = _load_json(SNAPSHOT_PATH, {"synced_at": None, "orders": [], "drafts": []})
    drafts = [_hydrate_draft_summary(draft) for draft in snapshot.get("drafts", [])]
    if drafts != snapshot.get("drafts", []):
        snapshot["drafts"] = drafts
        SNAPSHOT_PATH.write_text(json.dumps(snapshot, indent=2), encoding="utf-8")
    processed_log = _load_json(LOG_PATH, {"processed_suppliers": {}})
    gmail_status = gmail_connection_status()
    return {
        "dropship_subject": settings["email_subject"],
        "dropship_calvista_recipient": settings["calvista_recipient_email"],
        "dropship_claredale_recipient": settings["claredale_recipient_email"],
        "dropship_sender_display_name": settings["sender_display_name"],
        "dropship_cc_emails": settings["cc_emails"],
        "gmail_connected": gmail_status["connected"],
        "gmail_account_email": gmail_status["email"],
        "gmail_status_message": gmail_status["message"],
        "synced_at": snapshot.get("synced_at"),
        "synced_at_display": format_display_timestamp(snapshot.get("synced_at")),
        "orders": snapshot.get("orders", []),
        "drafts": drafts,
        "draft_history": _build_draft_history(processed_log),
        "processed_orders": _build_processed_orders(processed_log),
    }


def sync_processing_orders(progress_callback=None) -> dict[str, object]:
    from supplier_automation_logic import sync_supplier_order_groups
    from supplier_orders_logic import match_all_open_sales_order_lines

    supplier_maps = _load_supplier_maps_from_latest_warehouse_workbook()
    _emit_progress(progress_callback, 6, "Preparing dropship sync...", "Loading latest supplier workbook context.", 1)
    local_order_count = SalesOrder.query.filter(SalesOrder.is_archived.is_(False)).count()
    if local_order_count == 0:
        raise ValueError("No local supplier orders were found. Fetch Cin7 Supplier Orders in the Supplier Ordering Dashboard first.")
    _emit_progress(progress_callback, 20, "Reading local supplier orders...", f"{local_order_count} local orders ready for matching.", 2)
    _emit_progress(progress_callback, 62, "Matching supplier lines...", "Comparing local Cin7 lines against the latest supplier feed barcodes.", 3)
    match_all_open_sales_order_lines()
    _emit_progress(progress_callback, 84, "Grouping Calvista and Claredale orders...", "Building the email-ready supplier groups.", 4)
    sync_supplier_order_groups()
    processed_log = _load_json(LOG_PATH, {"processed_suppliers": {}})
    groups = (
        SupplierOrderGroup.query.filter(SupplierOrderGroup.status.in_(["Draft", "Approved", "Cart Prepared"]))
        .order_by(SupplierOrderGroup.updated_at.desc())
        .all()
    )
    visible_orders = []
    visible_supplier_count = 0
    order_map: dict[int, dict[str, object]] = {}

    for group in groups:
        supplier_name = (group.supplier.name if group.supplier else "").strip()
        if supplier_name not in {"Calvista", "Claredale"}:
            continue
        order = group.sales_order
        if not order:
            continue
        if getattr(order, "is_archived", False):
            continue
        supplier_key = f"{order.cin7_reference or ''}|{supplier_name}"
        if supplier_key in processed_log["processed_suppliers"]:
            continue
        if order.id not in order_map:
            raw_order = _raw_order_dict(order.raw_json)
            order_map[order.id] = {
                "reference": order.cin7_reference or "",
                "status": order.status or "",
                "stage": order.stage or "",
                "customer": _customer_summary_from_record(order, raw_order),
                "customer_lines": _customer_lines_from_record(order, raw_order),
                "supplier_matches": [],
            }
            visible_orders.append(order_map[order.id])
        items = [
            {
                "name": line.product_name or "",
                "part_no": line.supplier_sku or "",
                "barcode": line.barcode or "",
                "qty": _format_number(line.quantity),
            }
            for line in group.lines
        ]
        order_map[order.id]["supplier_matches"].append(
            {
                "supplier_name": supplier_name,
                "supplier_key": supplier_key,
                "recipient_email": _recipient_email_for_supplier(supplier_name),
                "items": _dropship_items_from_group_lines(group.lines, supplier_name, supplier_maps),
                "compose_subject": load_settings()["dropship_orders"]["email_subject"],
                "group_id": group.id,
            }
        )
        visible_supplier_count += 1

    snapshot = {
        "synced_at": datetime.now().isoformat(timespec="seconds"),
        "orders": visible_orders,
        "drafts": [],
    }
    SNAPSHOT_PATH.write_text(json.dumps(snapshot, indent=2), encoding="utf-8")
    _emit_progress(progress_callback, 100, "Dropship sync completed.", f"{len(visible_orders)} orders and {visible_supplier_count} supplier drafts ready.", 5)
    return {
        "synced_at": snapshot["synced_at"],
        "synced_at_display": format_display_timestamp(snapshot["synced_at"]),
        "order_count": len(visible_orders),
        "supplier_draft_count": visible_supplier_count,
        "orders": visible_orders,
        "drafts": [],
        "processed_orders": _build_processed_orders(processed_log),
    }


def _emit_progress(progress_callback, percent: int, label: str, detail: str = "", step_number: int | None = None) -> None:
    if not progress_callback:
        return
    progress_callback(
        {
            "percent": percent,
            "label": label,
            "detail": detail,
            "step_number": step_number or 0,
        }
    )


def prepare_draft_links() -> dict[str, object]:
    snapshot = _load_json(SNAPSHOT_PATH, {"synced_at": None, "orders": [], "drafts": []})
    orders = snapshot.get("orders", [])
    if not orders:
        raise ValueError("Sync Cin7 orders first so there are dropship orders to prepare.")

    settings = load_settings()["dropship_orders"]
    processed_log = _load_json(LOG_PATH, {"processed_suppliers": {}})
    drafts = []

    for order in orders:
        for supplier_match in order.get("supplier_matches", []):
            supplier_name = supplier_match["supplier_name"]
            supplier_key = supplier_match["supplier_key"]
            recipient = _recipient_email_for_supplier(supplier_name)
            body = _build_email_body(supplier_name, supplier_match["items"], order["customer_lines"])
            drafts.append(
                {
                    "reference": order["reference"],
                    "supplier_name": supplier_name,
                    "supplier_key": supplier_key,
                    "recipient_email": recipient,
                    "subject": settings["email_subject"],
                    "body": body,
                    "items": supplier_match["items"],
                    "customer_name": order["customer_lines"][0] if order.get("customer_lines") else order.get("customer", ""),
                    "customer_address": _draft_customer_address(order.get("customer_lines", [])),
                    "product_count": len(supplier_match["items"]),
                }
            )
            processed_log["processed_suppliers"][supplier_key] = {
                "reference": order["reference"],
                "supplier_name": supplier_name,
                "status": "draft_prepared",
                "prepared_at": datetime.now().isoformat(timespec="seconds"),
            }

    snapshot["drafts"] = drafts
    snapshot["orders"] = []
    SNAPSHOT_PATH.write_text(json.dumps(snapshot, indent=2), encoding="utf-8")
    LOG_PATH.write_text(json.dumps(processed_log, indent=2), encoding="utf-8")
    return {
        "synced_at": snapshot.get("synced_at"),
        "synced_at_display": format_display_timestamp(snapshot.get("synced_at")),
        "orders": [],
        "drafts": drafts,
        "draft_count": len(drafts),
    }


def mark_draft_sent(supplier_key: str) -> dict[str, object]:
    supplier_key = _clean_text(supplier_key)
    if not supplier_key:
        raise ValueError("Choose a draft to mark as sent.")

    snapshot = _load_json(SNAPSHOT_PATH, {"synced_at": None, "orders": [], "drafts": []})
    drafts = snapshot.get("drafts", [])
    matching_draft = next((draft for draft in drafts if draft.get("supplier_key") == supplier_key), None)
    if not matching_draft:
        raise ValueError("That draft could not be found. Sync again if the page is out of date.")

    processed_log = _load_json(LOG_PATH, {"processed_suppliers": {}})
    entry = processed_log["processed_suppliers"].setdefault(
        supplier_key,
        {
            "reference": matching_draft.get("reference", ""),
            "supplier_name": matching_draft.get("supplier_name", ""),
        },
    )
    entry["status"] = "sent"
    entry["sent_at"] = datetime.now().isoformat(timespec="seconds")
    LOG_PATH.write_text(json.dumps(processed_log, indent=2), encoding="utf-8")

    snapshot["drafts"] = [draft for draft in drafts if draft.get("supplier_key") != supplier_key]
    SNAPSHOT_PATH.write_text(json.dumps(snapshot, indent=2), encoding="utf-8")

    return {
        "remaining_drafts": snapshot["drafts"],
        "draft_history": _build_draft_history(processed_log),
        "sent_reference": matching_draft.get("reference", ""),
        "sent_supplier_name": matching_draft.get("supplier_name", ""),
    }


def clear_dropship_workspace() -> dict[str, object]:
    removed_files = []
    for path in (SNAPSHOT_PATH, LOG_PATH):
        if path.exists():
            path.unlink()
            removed_files.append(path.name)
    return {"removed_files": removed_files}


def gmail_connection_status() -> dict[str, object]:
    try:
        credentials = _load_gmail_credentials()
    except Exception as exc:  # noqa: BLE001
        return {
            "connected": False,
            "email": "",
            "message": f"Gmail credentials are saved, but the connection could not be checked right now: {exc}",
        }
    if not credentials:
        return {
            "connected": False,
            "email": "",
            "message": "Connect Gmail once to create drafts or send supplier emails from the app.",
        }
    try:
        service = _gmail_service(credentials)
        profile = service.users().getProfile(userId="me").execute()
        email = _clean_text(profile.get("emailAddress"))
        return {
            "connected": True,
            "email": email,
            "message": f"Connected as {email}" if email else "Gmail is connected.",
        }
    except Exception as exc:  # noqa: BLE001
        return {
            "connected": False,
            "email": "",
            "message": f"Gmail needs to be reconnected: {exc}",
        }


def build_gmail_authorization_url(redirect_uri: str) -> str:
    flow = _gmail_flow(redirect_uri)
    authorization_url, state = flow.authorization_url(
        access_type="offline",
        include_granted_scopes="true",
        prompt="consent",
    )
    GMAIL_OAUTH_STATE_PATH.write_text(
        json.dumps({"state": state, "redirect_uri": redirect_uri}, indent=2),
        encoding="utf-8",
    )
    return authorization_url


def complete_gmail_oauth(code: str, state: str, redirect_uri: str) -> dict[str, object]:
    saved = _load_json(GMAIL_OAUTH_STATE_PATH, {})
    expected_state = _clean_text(saved.get("state"))
    saved_redirect_uri = _clean_text(saved.get("redirect_uri"))
    if not expected_state or state != expected_state:
        raise ValueError("The Gmail OAuth state did not match. Start the Gmail connect step again.")
    flow = _gmail_flow(saved_redirect_uri or redirect_uri)
    flow.fetch_token(code=code)
    _save_gmail_credentials(flow.credentials)
    return gmail_connection_status()


def create_gmail_draft(supplier_key: str) -> dict[str, object]:
    draft = _find_prepared_draft(supplier_key)
    service = _gmail_service(_require_gmail_credentials())
    profile = service.users().getProfile(userId="me").execute()
    sender_email = _clean_text(profile.get("emailAddress"))
    message = _build_gmail_message(
        draft["recipient_email"],
        draft["subject"],
        draft["body"],
        sender_email=sender_email,
        cc_emails=_dropship_cc_list(),
    )
    created = service.users().drafts().create(userId="me", body={"message": {"raw": message}}).execute()
    processed_log = _load_json(LOG_PATH, {"processed_suppliers": {}})
    entry = processed_log["processed_suppliers"].setdefault(
        supplier_key,
        {
            "reference": draft.get("reference", ""),
            "supplier_name": draft.get("supplier_name", ""),
        },
    )
    entry["status"] = "gmail_draft_created"
    entry["gmail_draft_id"] = created.get("id", "")
    entry["draft_created_at"] = datetime.now().isoformat(timespec="seconds")
    LOG_PATH.write_text(json.dumps(processed_log, indent=2), encoding="utf-8")
    snapshot = _load_json(SNAPSHOT_PATH, {"synced_at": None, "orders": [], "drafts": []})
    snapshot["drafts"] = [item for item in snapshot.get("drafts", []) if item.get("supplier_key") != supplier_key]
    SNAPSHOT_PATH.write_text(json.dumps(snapshot, indent=2), encoding="utf-8")
    return {
        "reference": draft["reference"],
        "supplier_name": draft["supplier_name"],
        "draft_id": created.get("id", ""),
        "remaining_drafts": snapshot["drafts"],
        "draft_history": _build_draft_history(processed_log),
    }


def send_gmail_message(supplier_key: str) -> dict[str, object]:
    draft = _find_prepared_draft(supplier_key)
    service = _gmail_service(_require_gmail_credentials())
    profile = service.users().getProfile(userId="me").execute()
    sender_email = _clean_text(profile.get("emailAddress"))
    message = _build_gmail_message(
        draft["recipient_email"],
        draft["subject"],
        draft["body"],
        sender_email=sender_email,
        cc_emails=_dropship_cc_list(),
    )
    service.users().messages().send(userId="me", body={"raw": message}).execute()
    return mark_draft_sent(supplier_key)


def send_multiple_gmail_messages(supplier_keys: list[str]) -> dict[str, object]:
    keys = [_clean_text(key) for key in supplier_keys if _clean_text(key)]
    if not keys:
        raise ValueError("Tick at least one prepared supplier email before sending.")
    sent_refs = []
    snapshot = _load_json(SNAPSHOT_PATH, {"drafts": []})
    service = _gmail_service(_require_gmail_credentials())
    profile = service.users().getProfile(userId="me").execute()
    sender_email = _clean_text(profile.get("emailAddress"))
    for supplier_key in keys:
        draft = next((draft for draft in snapshot.get("drafts", []) if draft.get("supplier_key") == supplier_key), None)
        if not draft:
            continue
        message = _build_gmail_message(
            draft["recipient_email"],
            draft["subject"],
            draft["body"],
            sender_email=sender_email,
            cc_emails=_dropship_cc_list(),
        )
        service.users().messages().send(userId="me", body={"raw": message}).execute()
        sent_result = mark_draft_sent(supplier_key)
        snapshot["drafts"] = sent_result["remaining_drafts"]
        sent_refs.append(f"{draft.get('reference', '')} / {draft.get('supplier_name', '')}")
    processed_log = _load_json(LOG_PATH, {"processed_suppliers": {}})
    return {
        "remaining_drafts": snapshot.get("drafts", []),
        "draft_history": _build_draft_history(processed_log),
        "sent_count": len(sent_refs),
        "sent_refs": sent_refs,
    }


def _load_supplier_maps_from_latest_warehouse_workbook() -> dict[str, dict[str, dict[str, object]]]:
    workbook_path = _latest_warehouse_workbook_path()
    workbook = load_workbook(workbook_path, data_only=True)
    supplier_stock_map = _load_supplier_stock_from_cin7_sheet(workbook)

    calvista_map: dict[str, dict[str, object]] = {}
    for row in workbook["Calvista"].iter_rows(min_row=2, values_only=True):
        part_no = _clean_text(_cell(row, 0))
        description = _clean_text(_cell(row, 1))
        barcode = _normalize_barcode(_cell(row, 3))
        if barcode:
            calvista_map[barcode] = {
                "part_no": part_no,
                "description": description,
                "barcode": _clean_text(_cell(row, 3)),
                "stock_qty": supplier_stock_map["Calvista"].get(barcode, 0),
            }

    claredale_map: dict[str, dict[str, object]] = {}
    for row in workbook["Claredale"].iter_rows(min_row=2, values_only=True):
        sku = _clean_text(_cell(row, 1))
        barcode = _normalize_barcode(_cell(row, 2))
        name = _clean_text(_cell(row, 3))
        if barcode:
            claredale_map[barcode] = {
                "sku": sku,
                "name": name,
                "barcode": _clean_text(_cell(row, 2)),
                "stock_qty": supplier_stock_map["Claredale"].get(barcode, 0),
            }

    return {
        "Calvista": calvista_map,
        "Claredale": claredale_map,
    }


def _load_supplier_stock_from_cin7_sheet(workbook) -> dict[str, dict[str, float]]:
    stock_map = {"Calvista": {}, "Claredale": {}}
    if "Cin7" not in workbook.sheetnames:
        return stock_map
    for row in workbook["Cin7"].iter_rows(min_row=2, values_only=True):
        barcode = _normalize_barcode(_cell(row, 1))
        if not barcode:
            continue
        stock_map["Calvista"][barcode] = _to_number(_cell(row, 4))
        stock_map["Claredale"][barcode] = _to_number(_cell(row, 5))
    return stock_map


def _latest_warehouse_workbook_path() -> Path:
    jobs = sorted(GENERATED_DIR.glob("warehouse-job-*.json"), key=lambda path: path.stat().st_mtime, reverse=True)
    if not jobs:
        raise ValueError("Run the Warehouse SOH Update app first so there is a latest workbook to read from.")
    job_payload = json.loads(jobs[0].read_text(encoding="utf-8"))
    workbook_path = GENERATED_DIR / job_payload["output_filename"]
    if not workbook_path.exists():
        raise ValueError("The latest Warehouse SOH workbook could not be found. Run app #3 again first.")
    return workbook_path


def _fetch_processing_sales_orders() -> list[dict[str, object]]:
    orders = []
    page = 1
    rows_per_page = 250
    while True:
        query = urllib.parse.urlencode(
            {
                "fields": (
                    "reference,isApproved,status,stage,isVoid,email,mobile,phone,"
                    "deliveryFirstName,deliveryLastName,deliveryAddress1,deliveryAddress2,deliveryCity,"
                    "deliveryState,deliveryPostalCode,deliveryCountry,lineItems"
                ),
                "order": "createdDate desc",
                "page": page,
                "rows": rows_per_page,
            }
        )
        path = f"/v1/SalesOrders?{query}"
        batch = _cin7_request("GET", path)
        if not batch:
            break
        orders.extend(batch)
        if len(batch) < rows_per_page:
            break
        page += 1

    return [
        order
        for order in orders
        if bool(order.get("isApproved"))
        and _clean_text(order.get("stage")).lower() in {"open", "processing"}
        and not bool(order.get("isVoid"))
    ]


def _match_order_items(order: dict[str, object], supplier_maps: dict[str, dict[str, dict[str, object]]]) -> dict[str, list[dict[str, object]]]:
    matches = {"Claredale": [], "Calvista": []}
    for line_item in order.get("lineItems", []) or []:
        barcode = _normalize_barcode(line_item.get("barcode"))
        qty = _format_number(line_item.get("qty"))
        if not barcode:
            continue
        if barcode in supplier_maps["Claredale"]:
            supplier_row = supplier_maps["Claredale"][barcode]
            matches["Claredale"].append(
                {
                    "name": supplier_row["name"],
                    "part_no": supplier_row["sku"],
                    "barcode": supplier_row["barcode"],
                    "qty": qty,
                }
            )
        if barcode in supplier_maps["Calvista"]:
            supplier_row = supplier_maps["Calvista"][barcode]
            matches["Calvista"].append(
                {
                    "name": supplier_row["description"],
                    "part_no": supplier_row["part_no"],
                    "barcode": supplier_row["barcode"],
                    "qty": qty,
                }
            )
    return {key: value for key, value in matches.items() if value}


def _build_email_body(supplier_name: str, items: list[dict[str, object]], customer_lines: list[str]) -> str:
    dropship_settings = load_settings()["dropship_orders"]
    if supplier_name == "Claredale":
        greeting = f"Hi {dropship_settings['claredale_addressee_name'].strip() or 'Pat'}!"
        item_blocks = []
        for item in items:
            item_blocks.append(
                "\n".join(
                    [
                        item["name"],
                        f"Part No: {item['part_no']}",
                        f"Barcode: {item['barcode']}",
                        f"QTY: {item['qty']}",
                    ]
                )
            )
        return "\n\n".join(
            [
                greeting,
                "Could we please place a dropship order for our customer below:",
                "\n\n".join(item_blocks),
                "Customer Details",
                "\n".join(customer_lines),
                "Thank you",
                "Regards,\nRalf | Xsales",
            ]
        )

    greeting = f"Hi {dropship_settings['calvista_addressee_name'].strip() or 'Lisa'},"
    item_blocks = []
    for item in items:
        item_blocks.append(
            "\n".join(
                [
                    item["name"],
                    "Item Code:",
                    item["part_no"],
                    "Barcode:",
                    item["barcode"],
                    "Quantity:",
                    item["qty"],
                ]
            )
        )
    return "\n\n".join(
        [
            greeting,
            "Could we please place a dropship order for our customer below:",
            "\n\n".join(item_blocks),
            "*Customer details*",
            "\n".join(customer_lines),
            "Thank you.",
            "Regards,\nRALF | Xsales",
        ]
    )


def _dropship_items_from_group_lines(group_lines, supplier_name: str, supplier_maps: dict[str, dict[str, dict[str, object]]]) -> list[dict[str, object]]:
    items = []
    supplier_map = supplier_maps.get(supplier_name, {})
    for line in group_lines:
        barcode = _normalize_barcode(line.barcode)
        supplier_row = supplier_map.get(barcode, {})
        items.append(
            {
                "name": supplier_row.get("description") or supplier_row.get("name") or line.product_name or "",
                "part_no": supplier_row.get("part_no") or supplier_row.get("sku") or line.supplier_sku or "",
                "barcode": supplier_row.get("barcode") or line.barcode or "",
                "qty": _format_number(line.quantity),
                "supplier_stock_qty": _format_number(supplier_row.get("stock_qty", 0)),
                "supplier_has_stock": _to_number(supplier_row.get("stock_qty", 0)) > 0,
            }
        )
    return items


def _customer_summary(order: dict[str, object]) -> str:
    name = " ".join(part for part in [_clean_text(order.get("deliveryFirstName")), _clean_text(order.get("deliveryLastName"))] if part).strip()
    location = ", ".join(part for part in [_clean_text(order.get("deliveryCity")), _clean_text(order.get("deliveryState"))] if part)
    return " | ".join(part for part in [name, location] if part)


def _customer_lines(order: dict[str, object]) -> list[str]:
    lines = [
        " ".join(part for part in [_clean_text(order.get("deliveryFirstName")), _clean_text(order.get("deliveryLastName"))] if part).strip(),
        _clean_text(order.get("deliveryAddress1")),
        _clean_text(order.get("deliveryAddress2")),
        _delivery_city_state_postcode(order),
        _clean_text(order.get("deliveryCountry")) or "Australia",
        _clean_text(order.get("email")),
        _clean_text(order.get("mobile")) or _clean_text(order.get("phone")),
    ]
    return [line for line in lines if line]


def _draft_customer_address(customer_lines: list[str]) -> str:
    if not customer_lines:
        return ""
    address_lines = []
    for line in customer_lines[1:5]:
        cleaned = _clean_text(line)
        if cleaned:
            address_lines.append(cleaned)
    return " | ".join(address_lines)


def _hydrate_draft_summary(draft: dict[str, object]) -> dict[str, object]:
    hydrated = dict(draft)
    items = hydrated.get("items") or []
    if not hydrated.get("product_count"):
        hydrated["product_count"] = len(items)
    if hydrated.get("customer_name") and hydrated.get("customer_address"):
        return hydrated

    body = _clean_text(hydrated.get("body"))
    if not body:
        hydrated.setdefault("customer_name", "")
        hydrated.setdefault("customer_address", "")
        return hydrated

    lines = [line.strip() for line in body.splitlines()]
    marker_indexes = [
        index
        for index, line in enumerate(lines)
        if line.lower() in {"customer details", "*customer details*"}
    ]
    if not marker_indexes:
        hydrated.setdefault("customer_name", "")
        hydrated.setdefault("customer_address", "")
        return hydrated

    start = marker_indexes[0] + 1
    detail_lines = []
    for line in lines[start:]:
        if not line:
            continue
        if line.lower().startswith("thank you"):
            break
        detail_lines.append(line)

    if detail_lines and not hydrated.get("customer_name"):
        hydrated["customer_name"] = detail_lines[0]

    if not hydrated.get("customer_address"):
        address_lines = []
        for line in detail_lines[1:5]:
            lowered = line.lower()
            if "@" in line or lowered.startswith("+") or any(char.isdigit() for char in line) and lowered.replace(" ", "").isdigit():
                continue
            address_lines.append(line)
        hydrated["customer_address"] = " | ".join(address_lines)

    hydrated.setdefault("customer_name", "")
    hydrated.setdefault("customer_address", "")
    return hydrated


def _customer_summary_from_record(order_record, raw_order: dict[str, object]) -> str:
    name = order_record.customer_name or " ".join(
        part for part in [_clean_text(raw_order.get("deliveryFirstName")), _clean_text(raw_order.get("deliveryLastName"))] if part
    ).strip()
    location = _delivery_city_state_postcode(raw_order)
    return " | ".join(part for part in [name, location] if part)


def _customer_lines_from_record(order_record, raw_order: dict[str, object]) -> list[str]:
    line1 = _clean_text(raw_order.get("deliveryAddress1"))
    line2 = _clean_text(raw_order.get("deliveryAddress2"))
    city_line = _delivery_city_state_postcode(raw_order)
    lines = [
        order_record.customer_name or _customer_summary_from_record(order_record, raw_order).split(" | ")[0],
        line1,
        line2,
        city_line,
        _clean_text(raw_order.get("deliveryCountry")) or "Australia",
        _clean_text(raw_order.get("email")),
        _clean_text(raw_order.get("mobile")) or _clean_text(raw_order.get("phone")),
    ]
    return [line for line in lines if line]


def _delivery_city_state_postcode(order: dict[str, object]) -> str:
    pieces = [
        _clean_text(order.get("deliveryCity")),
        _clean_text(order.get("deliveryState")),
        _clean_text(order.get("deliveryPostalCode")),
    ]
    pieces = [piece for piece in pieces if piece]
    if len(pieces) >= 3:
        return f"{pieces[0]}, {pieces[1]} {pieces[2]}"
    return ", ".join(pieces)


def _recipient_email_for_supplier(supplier_name: str) -> str:
    settings = load_settings()["dropship_orders"]
    return settings["claredale_recipient_email"] if supplier_name == "Claredale" else settings["calvista_recipient_email"]


def _gmail_flow(redirect_uri: str):
    from google_auth_oauthlib.flow import Flow

    gmail_settings = load_settings()["gmail"]
    client_config = {
        "web": {
            "client_id": gmail_settings["oauth_client_id"],
            "client_secret": gmail_settings["oauth_client_secret"],
            "auth_uri": "https://accounts.google.com/o/oauth2/auth",
            "token_uri": "https://oauth2.googleapis.com/token",
        }
    }
    return Flow.from_client_config(client_config, scopes=GMAIL_SCOPES, redirect_uri=redirect_uri)


def _load_gmail_credentials():
    if not GMAIL_TOKEN_PATH.exists():
        return None
    from google.auth.transport.requests import Request
    from google.oauth2.credentials import Credentials

    payload = json.loads(GMAIL_TOKEN_PATH.read_text(encoding="utf-8"))
    credentials = Credentials.from_authorized_user_info(payload, GMAIL_SCOPES)
    if credentials.expired and credentials.refresh_token:
        credentials.refresh(Request())
        _save_gmail_credentials(credentials)
    return credentials


def _save_gmail_credentials(credentials) -> None:
    GMAIL_TOKEN_PATH.write_text(credentials.to_json(), encoding="utf-8")


def _require_gmail_credentials():
    credentials = _load_gmail_credentials()
    if not credentials:
        raise ValueError("Connect Gmail first before creating drafts or sending emails.")
    return credentials


def _gmail_service(credentials):
    from googleapiclient.discovery import build

    return build("gmail", "v1", credentials=credentials, cache_discovery=False)


def _build_gmail_message(
    recipient: str,
    subject: str,
    body: str,
    *,
    sender_email: str,
    cc_emails: list[str] | None = None,
) -> str:
    sender_name = load_settings()["dropship_orders"]["sender_display_name"].strip() or "Dispatch Team"
    message = MIMEText(body)
    message["from"] = f"{sender_name} <{sender_email}>" if sender_email else sender_name
    message["to"] = recipient
    if cc_emails:
        message["cc"] = ", ".join(cc_emails)
    message["subject"] = subject
    return base64.urlsafe_b64encode(message.as_bytes()).decode("utf-8")


def _find_prepared_draft(supplier_key: str) -> dict[str, object]:
    supplier_key = _clean_text(supplier_key)
    snapshot = _load_json(SNAPSHOT_PATH, {"drafts": []})
    draft = next((draft for draft in snapshot.get("drafts", []) if draft.get("supplier_key") == supplier_key), None)
    if not draft:
        raise ValueError("That prepared email could not be found. Prepare the dropship emails again if needed.")
    return draft


def _dropship_cc_list() -> list[str]:
    raw = load_settings()["dropship_orders"]["cc_emails"]
    return [email.strip() for email in (raw or "").split(",") if email.strip()]


def _cin7_request(method: str, path: str):
    api_username, connection_key = cin7_credentials()
    base_url = "https://api.cin7.com/api"
    auth_value = base64.b64encode(f"{api_username}:{connection_key}".encode("utf-8")).decode("ascii")
    headers = {"Authorization": f"Basic {auth_value}", "Accept": "application/json"}
    request = urllib.request.Request(f"{base_url}{path}", headers=headers, method=method)
    try:
        with urllib.request.urlopen(request) as response:
            raw = response.read().decode("utf-8")
            return json.loads(raw) if raw else None
    except urllib.error.HTTPError as exc:
        raise ValueError(f"Cin7 API returned {exc.code}: {exc.read().decode('utf-8', errors='replace')}") from exc
    except urllib.error.URLError as exc:
        raise ValueError(f"Could not reach the Cin7 API: {exc.reason}") from exc


def _load_json(path: Path, default):
    if not path.exists():
        return default
    return json.loads(path.read_text(encoding="utf-8"))


def _raw_order_dict(raw_json: str | None) -> dict[str, object]:
    if not raw_json:
        return {}
    try:
        payload = json.loads(raw_json)
    except json.JSONDecodeError:
        return {}
    return payload if isinstance(payload, dict) else {}


def _build_draft_history(processed_log: dict[str, object]) -> list[dict[str, object]]:
    entries = []
    for supplier_key, details in processed_log.get("processed_suppliers", {}).items():
        entries.append(
            {
                "supplier_key": supplier_key,
                "reference": details.get("reference", ""),
                "supplier_name": details.get("supplier_name", ""),
                "status": details.get("status", ""),
                "prepared_at": details.get("prepared_at", ""),
                "prepared_at_display": format_display_timestamp(details.get("prepared_at")),
                "sent_at": details.get("sent_at", ""),
                "sent_at_display": format_display_timestamp(details.get("sent_at")),
            }
        )
    return sorted(entries, key=lambda item: item.get("sent_at") or item.get("prepared_at") or "", reverse=True)


def _build_processed_orders(processed_log: dict[str, object]) -> list[dict[str, object]]:
    order_map: dict[str, dict[str, object]] = {}
    for supplier_key, details in processed_log.get("processed_suppliers", {}).items():
        reference = details.get("reference", "")
        if not reference:
            continue
        order_entry = order_map.setdefault(
            reference,
            {
                "reference": reference,
                "statuses": [],
                "latest_timestamp": "",
            },
        )
        prepared_at = details.get("prepared_at", "")
        draft_created_at = details.get("draft_created_at", "")
        sent_at = details.get("sent_at", "")
        latest = sent_at or draft_created_at or prepared_at or ""
        order_entry["statuses"].append(
            {
                "supplier_key": supplier_key,
                "supplier_name": details.get("supplier_name", ""),
                "status": details.get("status", ""),
                "prepared_at_display": format_display_timestamp(prepared_at),
                "draft_created_at_display": format_display_timestamp(draft_created_at),
                "sent_at_display": format_display_timestamp(sent_at),
            }
        )
        if latest > order_entry["latest_timestamp"]:
            order_entry["latest_timestamp"] = latest
    processed_orders = list(order_map.values())
    processed_orders.sort(key=lambda item: item.get("latest_timestamp", ""), reverse=True)
    return processed_orders


def _normalize_barcode(value) -> str:
    text = _clean_text(value)
    digits_only = "".join(char for char in text if char.isdigit())
    if digits_only:
        normalized = digits_only.lstrip("0")
        return normalized or "0"
    return text.upper()


def _to_number(value) -> float:
    if value in (None, "", '""'):
        return 0.0
    try:
        return float(str(value).replace(",", "").strip())
    except ValueError:
        return 0.0


def _format_number(value) -> str:
    number = _to_number(value)
    if number.is_integer():
        return str(int(number))
    return f"{number:g}"


def _cell(row, index: int):
    return row[index] if row and len(row) > index else ""


def _clean_text(value) -> str:
    if value is None:
        return ""
    return str(value).strip()
