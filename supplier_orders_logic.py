from __future__ import annotations

import json
import os
import time
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any

import requests
from openpyxl import load_workbook
from sqlalchemy import or_

from settings_store import load_settings
from supplier_orders_models import (
    ActionLog,
    ManualMapping,
    SalesOrder,
    SalesOrderLine,
    Supplier,
    SupplierFeedItem,
    SupplierOrderGroup,
    SupplierOrderGroupLine,
    db,
)


DEFAULT_CIN7_BASE_URL = "https://api.cin7.com/api"
MAX_RATE_LIMIT_RETRIES = 5
BASE_DIR = Path(__file__).resolve().parent
GENERATED_DIR = BASE_DIR / "generated"
MATCH_STATUS_UNMATCHED = "Unmatched"
MATCH_STATUS_MATCHED = "Matched"
MATCH_STATUS_NEEDS_MANUAL = "Needs Manual Mapping"
MATCH_STATUS_NO_SUPPLIER = "No Supplier Match"
MATCH_STATUS_NO_AVAILABLE = "No Available Supplier"
MATCH_STATUS_NEEDS_REVIEW = "Needs Review"
MATCH_STATUS_MISSING_BARCODE = "Missing Barcode"
MATCH_FILTERS = [
    MATCH_STATUS_MATCHED,
    MATCH_STATUS_NEEDS_REVIEW,
    MATCH_STATUS_MISSING_BARCODE,
    MATCH_STATUS_NO_SUPPLIER,
    MATCH_STATUS_NO_AVAILABLE,
    MATCH_STATUS_NEEDS_MANUAL,
]
WAREHOUSE_SHEET_NAME = "Cin7"
WAREHOUSE_SUPPLIER_COLUMNS = {
    "Calvista": 4,
    "Claredale": 5,
    "Fleshlight": 6,
    "Lonbrook": 7,
    "Love in Leather": 8,
    "Windsor": 9,
}
WAREHOUSE_FEED_SHEETS = {
    "Calvista": {"sheet": "Calvista", "barcode_col": 3, "sku_col": 4, "name_col": 1, "price_col": 30, "qty_col": 2, "status_col": None, "url_col": 26},
    "Claredale": {"sheet": "Claredale", "barcode_col": 2, "sku_col": 1, "name_col": 3, "price_col": 9, "qty_col": None, "status_col": 12, "url_col": 13},
    "Fleshlight": {"sheet": "Fleshlight", "barcode_col": 7, "sku_col": 6, "name_col": 1, "price_col": 17, "qty_col": 9, "status_col": None, "url_col": 2},
    "Lonbrook": {"sheet": "Lonbrook", "barcode_col": 6, "sku_col": 2, "name_col": 0, "price_col": 4, "qty_col": 3, "status_col": 25, "url_col": 19},
    "Love in Leather": {"sheet": "Love in Leather", "barcode_col": 2, "sku_col": 1, "name_col": 1, "price_col": 3, "qty_col": 5, "status_col": 4, "url_col": 6},
    "Windsor": {"sheet": "Windsor", "barcode_col": 23, "sku_col": 13, "name_col": 1, "price_col": 19, "qty_col": 16, "status_col": 6, "url_col": 24},
}


@dataclass
class WorkbookFeedItem:
    id: int | None
    supplier_id: int
    supplier: Supplier
    supplier_sku: str
    barcode: str
    product_name: str
    price: float | None
    stock_quantity: float | None
    stock_status: str
    product_url: str
    raw_json: str


class Cin7SupplierOrdersClient:
    def __init__(self, api_username: str, api_key: str, base_url: str):
        self.api_username = api_username
        self.api_key = api_key
        self.base_url = base_url.rstrip("/")
        self.session = requests.Session()
        self.session.auth = (api_username, api_key)
        self.session.headers.update({"Accept": "application/json"})

    @classmethod
    def from_env(cls) -> "Cin7SupplierOrdersClient":
        settings = load_settings()
        api_username = (
            os.environ.get("CIN7_API_USERNAME", "").strip()
            or settings.get("cin7", {}).get("api_username", "").strip()
        )
        api_key = (
            os.environ.get("CIN7_API_KEY", "").strip()
            or settings.get("cin7", {}).get("connection_key", "").strip()
        )
        base_url = os.environ.get("CIN7_BASE_URL", DEFAULT_CIN7_BASE_URL).strip() or DEFAULT_CIN7_BASE_URL
        if not api_username or not api_key:
            raise ValueError("Set Cin7 API credentials in Settings or define CIN7_API_USERNAME and CIN7_API_KEY in .env before fetching supplier orders.")
        return cls(api_username, api_key, base_url)

    def fetch_sales_orders(self, page: int, rows: int) -> list[dict[str, Any]]:
        params = {
            # Defensive field list: we keep raw JSON anyway because Cin7 field names can vary between tenants.
            "fields": (
                "id,reference,orderNo,createdDate,modifiedDate,stage,status,isApproved,isVoid,"
                "customerFirstName,customerLastName,firstName,lastName,email,mobile,phone,"
                "deliveryFirstName,deliveryLastName,deliveryAddress1,deliveryAddress2,deliveryCity,"
                "deliveryState,deliveryPostalCode,deliveryCountry,source,sourceName,channel,"
                "integrationName,externalId,externalOrderId,integrationReference,marketplaceReference,"
                "lineItems"
            ),
            "order": "createdDate desc",
            "page": page,
            "rows": rows,
        }
        attempt = 0
        while True:
            response = self.session.get(f"{self.base_url}/v1/SalesOrders", params=params, timeout=120)
            if response.status_code != 429:
                response.raise_for_status()
                payload = response.json()
                if isinstance(payload, list):
                    return payload
                raise ValueError("Cin7 sales order response was not the expected list format.")

            attempt += 1
            if attempt > MAX_RATE_LIMIT_RETRIES:
                response.raise_for_status()

            retry_after = response.headers.get("Retry-After", "").strip()
            wait_seconds = _parse_retry_after(retry_after) or min(2**attempt, 30)
            _log_action(
                "cin7_fetch",
                "warning",
                "Cin7 rate limit hit while fetching supplier orders. Retrying.",
                {"page": page, "attempt": attempt, "wait_seconds": wait_seconds},
            )
            time.sleep(wait_seconds)

    def validate_credentials(self) -> None:
        response = self.session.get(
            f"{self.base_url}/v1/Branches",
            params={"rows": 1},
            timeout=20,
        )
        try:
            response.raise_for_status()
        except requests.HTTPError as exc:
            detail = response.text.strip()
            if response.status_code in {401, 403}:
                raise ValueError("Cin7 API credentials were rejected. Check the saved API username and connection key in Settings.") from exc
            raise ValueError(f"Cin7 API check failed with HTTP {response.status_code}: {detail or 'No response body returned.'}") from exc
        except requests.RequestException as exc:
            raise ValueError(f"Could not reach Cin7 while checking the API credentials: {exc}") from exc

        try:
            payload = response.json()
        except ValueError as exc:
            raise ValueError("Cin7 API check did not return valid JSON. Please verify the Cin7 base URL and credentials.") from exc
        if not isinstance(payload, list):
            raise ValueError("Cin7 API check returned an unexpected response. Please verify the saved Cin7 credentials.")


def supplier_orders_context(status_filter: str | None = None) -> dict[str, Any]:
    orders_query = SalesOrder.query.filter(SalesOrder.is_archived.is_(False)).order_by(SalesOrder.updated_at.desc())
    if status_filter:
        orders_query = orders_query.join(SalesOrder.lines).filter(SalesOrderLine.match_status == status_filter).distinct()
    orders = orders_query.limit(100).all()
    for order in orders:
        _attach_order_match_counts(order)
    recent_logs = ActionLog.query.order_by(ActionLog.created_at.desc()).limit(20).all()
    return {
        "orders": orders,
        "recent_logs": recent_logs,
        "order_count": SalesOrder.query.count(),
        "active_order_count": SalesOrder.query.filter(SalesOrder.is_archived.is_(False)).count(),
        "archived_order_count": SalesOrder.query.filter(SalesOrder.is_archived.is_(True)).count(),
        "line_count": SalesOrderLine.query.count(),
        "selected_status_filter": status_filter or "",
        "status_filters": MATCH_FILTERS,
        "status_totals": _line_status_totals(),
    }


def fetch_and_store_supplier_orders(progress_callback=None, clear_existing: bool = False) -> dict[str, Any]:
    client = Cin7SupplierOrdersClient.from_env()
    max_pages = 50 if clear_existing else 5
    if clear_existing:
        _emit_progress(progress_callback, 5, "Clearing local order list...", "Removing previously stored supplier-order records.", 1)
        _clear_existing_supplier_orders()
    else:
        _emit_progress(progress_callback, 5, "Checking local order list...", "Keeping existing supplier-order records and adding new Cin7 orders only.", 1)
    rows_per_page = 250
    page = 1
    fetched_candidates = 0
    saved_orders = 0
    saved_lines = 0
    skipped_non_shopify = 0
    skipped_not_processing = 0
    skipped_existing = 0

    while True:
        _emit_progress(progress_callback, min(15 + ((page - 1) * 18), 72), f"Fetching Cin7 sales orders (page {page})...", f"Reading up to {rows_per_page} Cin7 sales orders.", page + 1)
        try:
            batch = client.fetch_sales_orders(page=page, rows=rows_per_page)
        except requests.RequestException as exc:
            _log_action("cin7_fetch", "error", "Cin7 API request failed.", {"page": page, "error": str(exc)})
            raise ValueError(f"Cin7 API request failed on page {page}: {exc}") from exc
        except Exception as exc:  # noqa: BLE001
            _log_action("cin7_fetch", "error", "Cin7 sales order fetch parsing failed.", {"page": page, "error": str(exc)})
            raise

        if not batch:
            break

        _emit_progress(
            progress_callback,
            min(25 + ((page - 1) * 18), 82),
            f"Processing Cin7 sales orders (page {page})...",
            f"{len(batch)} orders received from Cin7.",
            page + 1,
        )
        for raw_order in batch:
            fetched_candidates += 1
            try:
                if not _is_processing_candidate(raw_order):
                    skipped_not_processing += 1
                    continue

                shopify_meta = _extract_shopify_metadata(raw_order)
                if not shopify_meta["is_shopify_related"]:
                    skipped_non_shopify += 1
                    continue

                if not clear_existing and _sales_order_exists(raw_order):
                    skipped_existing += 1
                    continue

                order_record, line_count = _upsert_sales_order(raw_order, shopify_meta)
                saved_orders += 1
                saved_lines += line_count
            except Exception as exc:  # noqa: BLE001
                _log_action(
                    "sales_order_parse",
                    "error",
                    "Cin7 sales order parsing failed.",
                    {
                        "reference": _clean_text(raw_order.get("reference") or raw_order.get("orderNo")),
                        "error": str(exc),
                    },
                )

        if len(batch) < rows_per_page:
            break
        if page >= max_pages:
            break
        page += 1

    _emit_progress(progress_callback, 92, "Finalising local supplier-order data...", f"{saved_orders} orders and {saved_lines} lines saved locally.", page + 2)
    summary = {
        "mode": "full_refresh" if clear_existing else "new_only",
        "max_pages": max_pages,
        "pages_scanned": page,
        "fetched_candidates": fetched_candidates,
        "saved_orders": saved_orders,
        "saved_lines": saved_lines,
        "skipped_non_shopify": skipped_non_shopify,
        "skipped_not_processing": skipped_not_processing,
        "skipped_existing": skipped_existing,
        "finished_at": datetime.now().isoformat(timespec="seconds"),
    }
    _log_action("cin7_fetch", "info", "Cin7 supplier-order fetch completed.", summary)
    _emit_progress(progress_callback, 100, "Cin7 supplier-order fetch completed.", f"{saved_orders} orders saved.", page + 3)
    return summary


def validate_supplier_order_api_credentials() -> None:
    client = Cin7SupplierOrdersClient.from_env()
    client.validate_credentials()


def clear_supplier_order_workspace() -> dict[str, Any]:
    _clear_existing_supplier_orders()
    summary = {
        "cleared_tables": [
            "supplier_order_group_lines",
            "supplier_order_groups",
            "sales_order_lines",
            "sales_orders",
        ]
    }
    _log_action("cin7_fetch", "info", "Cleared local supplier-order workspace.", summary)
    return summary


def _clear_existing_supplier_orders() -> None:
    SupplierOrderGroupLine.query.delete()
    SupplierOrderGroup.query.delete()
    SalesOrderLine.query.delete()
    SalesOrder.query.delete()
    db.session.commit()


def _sales_order_exists(raw_order: dict[str, Any]) -> bool:
    cin7_order_id = _clean_text(
        raw_order.get("id")
        or raw_order.get("salesOrderId")
        or raw_order.get("orderId")
        or raw_order.get("reference")
        or raw_order.get("orderNo")
    )
    if not cin7_order_id:
        return False
    return db.session.query(SalesOrder.id).filter_by(cin7_order_id=cin7_order_id).first() is not None


def get_supplier_order_or_404(order_id: int, status_filter: str | None = None) -> SalesOrder:
    order = SalesOrder.query.get(order_id)
    if not order:
        raise ValueError("That supplier order could not be found.")
    _attach_order_match_counts(order)
    order.filtered_lines = _filtered_lines(order.lines, status_filter)
    order.selected_status_filter = status_filter or ""
    order.status_filters = MATCH_FILTERS
    return order


def build_split_preview(order_id: int) -> dict[str, Any]:
    order = SalesOrder.query.get(order_id)
    if not order:
        raise ValueError("That supplier order could not be found.")

    matched_lines = [line for line in order.lines if line.match_status == MATCH_STATUS_MATCHED and line.matched_supplier]
    if len(matched_lines) < 2:
        raise ValueError("This order needs at least two matched supplier groups before a split preview makes sense.")

    grouped: dict[str, list[SalesOrderLine]] = {}
    for line in matched_lines:
        supplier_name = line.matched_supplier.name
        grouped.setdefault(supplier_name, []).append(line)

    if len(grouped) < 2:
        raise ValueError("This order only has one matched supplier group, so there is nothing to split.")

    ordered_groups = sorted(
        grouped.items(),
        key=lambda item: (-len(item[1]), item[0]),
    )

    original_ref = order.cin7_reference or order.cin7_order_id or "Original"
    suffix_index = 0
    steps: list[dict[str, Any]] = []
    current_ref = original_ref

    def suffix_for(index: int) -> str:
        return chr(ord("A") + index)

    kept_supplier_name, kept_lines = ordered_groups[0]
    remaining_groups = ordered_groups[1:]
    for supplier_name, lines in remaining_groups:
        new_ref = f"{original_ref}{suffix_for(suffix_index)}"
        suffix_index += 1
        steps.append(
            {
                "from_reference": current_ref,
                "keep_supplier": kept_supplier_name,
                "keep_lines": [_preview_line(line) for line in kept_lines],
                "backorder_supplier": supplier_name,
                "backorder_lines": [_preview_line(line) for line in lines],
                "new_reference": new_ref,
                "revert_stage_to": order.stage or "",
                "revert_status_to": order.status or "",
            }
        )
        current_ref = new_ref
        kept_supplier_name = supplier_name
        kept_lines = lines

    return {
        "order_reference": original_ref,
        "original_stage": order.stage or "",
        "original_status": order.status or "",
        "supplier_group_count": len(ordered_groups),
        "supplier_groups": [
            {
                "supplier_name": supplier_name,
                "line_count": len(lines),
                "lines": [_preview_line(line) for line in lines],
            }
            for supplier_name, lines in ordered_groups
        ],
        "steps": steps,
        "note": "This is a local preview only. No Cin7 changes are made.",
    }


def match_all_open_sales_order_lines() -> dict[str, Any]:
    lines = (
        SalesOrderLine.query.join(SalesOrder)
        .filter(SalesOrder.stage.ilike("processing"))
        .filter(SalesOrder.is_archived.is_(False))
        .order_by(SalesOrder.updated_at.desc(), SalesOrderLine.id.asc())
        .all()
    )
    summary = _match_lines(lines)
    _log_action("supplier_match", "info", "Matched all open supplier sales order lines.", summary)
    return summary


def match_order_lines(order_id: int) -> dict[str, Any]:
    order = SalesOrder.query.get(order_id)
    if not order:
        raise ValueError("That supplier order could not be found.")
    summary = _match_lines(order.lines)
    summary["order_id"] = order_id
    summary["order_reference"] = order.cin7_reference
    _log_action("supplier_match", "info", "Matched one supplier order.", summary)
    return summary


def archive_sales_order(order_id: int, reason: str = "") -> dict[str, Any]:
    order = SalesOrder.query.get(order_id)
    if not order:
        raise ValueError("That supplier order could not be found.")
    order.is_archived = True
    order.archived_reason = reason.strip() or "Archived from supplier-order workflow."
    order.archived_at = datetime.utcnow()
    db.session.commit()
    summary = {
        "order_id": order.id,
        "reference": order.cin7_reference or "",
        "reason": order.archived_reason,
    }
    _log_action("supplier_order_archive", "info", "Archived supplier order locally.", summary)
    return summary


def rematch_sales_order_line(line_id: int) -> dict[str, Any]:
    line = SalesOrderLine.query.get(line_id)
    if not line:
        raise ValueError("That sales order line could not be found.")
    order_lines = (
        SalesOrderLine.query.filter_by(sales_order_id=line.sales_order_id)
        .order_by(SalesOrderLine.id.asc())
        .all()
    )
    _match_lines(order_lines)
    db.session.refresh(line)
    summary = {
        "line_id": line_id,
        "order_id": line.sales_order_id,
        "status": line.match_status,
        "supplier": line.matched_supplier.name if line.matched_supplier else "",
        "reason": line.match_reason or "",
    }
    _log_action("supplier_match", "info", "Rematched one sales order line.", summary)
    return summary


def get_sales_order_line_or_404(line_id: int) -> SalesOrderLine:
    line = SalesOrderLine.query.get(line_id)
    if not line:
        raise ValueError("That sales order line could not be found.")
    return line


def search_supplier_feed_items(query_text: str, line: SalesOrderLine, limit: int = 25) -> list[SupplierFeedItem]:
    search_text = (query_text or "").strip()
    if not search_text:
        return []

    normalized_barcode = _normalize_barcode(search_text)
    filters = []
    if normalized_barcode:
        filters.append(SupplierFeedItem.barcode == normalized_barcode)
    filters.append(SupplierFeedItem.supplier_sku.ilike(f"%{search_text}%"))
    filters.append(SupplierFeedItem.product_name.ilike(f"%{search_text}%"))

    query = (
        SupplierFeedItem.query.join(Supplier)
        .filter(Supplier.is_active.is_(True))
        .filter(or_(*filters))
        .order_by(Supplier.name.asc(), SupplierFeedItem.product_name.asc())
    )
    items = query.limit(limit).all()
    for item in items:
        item.availability = _availability_state(item)
        item.display_price = _resolved_price(item)
        item.display_stock_status = _resolved_stock_status(item)
        item.display_stock_quantity = _resolved_stock_quantity(item)
    return items


def apply_manual_override(line_id: int, supplier_feed_item_id: int, notes: str = "") -> dict[str, Any]:
    line = SalesOrderLine.query.get(line_id)
    if not line:
        raise ValueError("That sales order line could not be found.")

    feed_item = SupplierFeedItem.query.get(supplier_feed_item_id)
    if not feed_item:
        raise ValueError("That supplier feed item could not be found.")

    mapping = (
        ManualMapping.query.filter(
            or_(
                ManualMapping.barcode == _normalize_barcode(line.barcode),
                ManualMapping.product_code == _clean_text(line.product_code),
            )
        )
        .order_by(ManualMapping.updated_at.desc())
        .first()
    )
    if not mapping:
        mapping = ManualMapping()
        db.session.add(mapping)

    mapping.barcode = _normalize_barcode(line.barcode)
    mapping.product_code = _clean_text(line.product_code)
    mapping.supplier_id = feed_item.supplier_id
    mapping.supplier_feed_item_id = feed_item.id
    mapping.supplier_sku = _clean_text(feed_item.supplier_sku)
    mapping.product_url = _clean_text(feed_item.product_url)
    mapping.notes = (notes or "").strip()

    _apply_selected_feed_item(
        line,
        feed_item,
        MATCH_STATUS_MATCHED,
        "Manually selected supplier feed item.",
        "manual_override",
    )
    db.session.commit()

    summary = {
        "line_id": line.id,
        "order_id": line.sales_order_id,
        "supplier": feed_item.supplier.name if feed_item.supplier else "",
        "supplier_sku": line.matched_supplier_sku,
    }
    _log_action("supplier_manual_override", "info", "Applied manual supplier override.", summary)
    return summary


def _annotate_order_supplier_hints(order: SalesOrder, supplier_index: dict[str, dict[str, Any]]) -> None:
    matched_lines = 0
    total_lines = 0
    supplier_totals: dict[str, int] = {}

    for line in order.lines:
        _decorate_line_display(line)
        total_lines += 1
        hint = _supplier_hint_for_barcode(line.barcode, supplier_index)
        line.supplier_hint = hint["supplier_text"]
        line.supplier_hint_count = hint["supplier_count"]
        line.supplier_code_hint = hint["product_code"]
        line.supplier_stock_map = hint["supplier_stock_map"]
        line.supplier_match_found = hint["matched"]
        if hint["matched"]:
            matched_lines += 1
            for supplier_name in hint["supplier_names"]:
                supplier_totals[supplier_name] = supplier_totals.get(supplier_name, 0) + 1

    order.supplier_hint_summary = ", ".join(
        f"{supplier} ({count})"
        for supplier, count in sorted(supplier_totals.items(), key=lambda item: (-item[1], item[0]))
    ) or "No supplier matches from the latest warehouse workbook"
    order.supplier_hint_match_count = matched_lines
    order.supplier_hint_total_lines = total_lines


def _decorate_line_display(line: SalesOrderLine) -> None:
    if line.matched_supplier_feed_item:
        line.display_stock_status = _resolved_stock_status(line.matched_supplier_feed_item)
        line.display_stock_quantity = _resolved_stock_quantity(line.matched_supplier_feed_item)
    else:
        line.display_stock_status = ""
        line.display_stock_quantity = None


def _supplier_hint_for_barcode(barcode: Any, supplier_index: dict[str, dict[str, Any]]) -> dict[str, Any]:
    normalized_barcode = _normalize_barcode(barcode)
    if not normalized_barcode:
        return {
            "matched": False,
            "supplier_text": "Missing barcode",
            "supplier_names": [],
            "supplier_count": 0,
            "product_code": "",
            "supplier_stock_map": {},
        }

    entry = supplier_index.get(normalized_barcode)
    if not entry:
        return {
            "matched": False,
            "supplier_text": "No match in latest warehouse workbook",
            "supplier_names": [],
            "supplier_count": 0,
            "product_code": "",
            "supplier_stock_map": {},
        }

    matched_supplier_names = entry["matched_supplier_names"]
    supplier_stock_map = {
        supplier_name: entry["supplier_stock_map"].get(supplier_name, 0)
        for supplier_name in matched_supplier_names
    }
    supplier_names = sorted(matched_supplier_names)
    supplier_text = ", ".join(
        f"{name} ({int(quantity) if quantity == int(quantity) else quantity})"
        for name, quantity in supplier_stock_map.items()
    )
    if not supplier_text:
        supplier_text = "No match in latest supplier feed files"

    return {
        "matched": bool(supplier_names),
        "supplier_text": supplier_text,
        "supplier_names": supplier_names,
        "supplier_count": len(supplier_names),
        "product_code": entry["product_code"],
        "supplier_stock_map": supplier_stock_map,
    }


def _load_latest_warehouse_supplier_index() -> tuple[dict[str, dict[str, Any]], str]:
    workbook_files = sorted(GENERATED_DIR.glob("*SOH Update.xlsx"), key=lambda path: path.stat().st_mtime, reverse=True)
    if not workbook_files:
        return {}, ""

    workbook_path = workbook_files[0]
    workbook = load_workbook(workbook_path, read_only=True, data_only=True)
    if WAREHOUSE_SHEET_NAME not in workbook.sheetnames:
        return {}, workbook_path.name

    feed_barcode_sets = _load_feed_barcode_sets(workbook)

    ws = workbook[WAREHOUSE_SHEET_NAME]
    supplier_index: dict[str, dict[str, Any]] = {}
    for row in ws.iter_rows(min_row=2, values_only=True):
        code = _clean_text(_cell(row, 0))
        barcode = _normalize_barcode(_cell(row, 1))
        if not barcode:
            continue
        supplier_stock_map = {
            supplier_name: _to_number(_cell(row, column_index))
            for supplier_name, column_index in WAREHOUSE_SUPPLIER_COLUMNS.items()
        }
        matched_supplier_names = [
            supplier_name
            for supplier_name, barcode_set in feed_barcode_sets.items()
            if barcode in barcode_set
        ]
        supplier_index[barcode] = {
            "product_code": code,
            "supplier_stock_map": supplier_stock_map,
            "matched_supplier_names": matched_supplier_names,
        }
    return supplier_index, workbook_path.name


def _load_feed_barcode_sets(workbook) -> dict[str, set[str]]:
    feed_sets: dict[str, set[str]] = {}
    for supplier_name, config in WAREHOUSE_FEED_SHEETS.items():
        sheet_name = config["sheet"]
        barcode_col = config["barcode_col"]
        if sheet_name not in workbook.sheetnames:
            feed_sets[supplier_name] = set()
            continue
        ws = workbook[sheet_name]
        barcode_set: set[str] = set()
        for row in ws.iter_rows(min_row=2, values_only=True):
            barcode = _normalize_barcode(_cell(row, barcode_col))
            if barcode:
                barcode_set.add(barcode)
        feed_sets[supplier_name] = barcode_set
    return feed_sets


def _load_latest_workbook_feed_candidate_index() -> tuple[dict[str, list[WorkbookFeedItem]], str]:
    workbook_files = sorted(GENERATED_DIR.glob("*SOH Update.xlsx"), key=lambda path: path.stat().st_mtime, reverse=True)
    if not workbook_files:
        return {}, ""

    workbook_path = workbook_files[0]
    workbook = load_workbook(workbook_path, read_only=True, data_only=True)
    supplier_records = _ensure_supplier_records(list(WAREHOUSE_FEED_SHEETS.keys()))
    candidate_index: dict[str, list[WorkbookFeedItem]] = {}

    for supplier_name, config in WAREHOUSE_FEED_SHEETS.items():
        sheet_name = config["sheet"]
        if sheet_name not in workbook.sheetnames:
            continue
        ws = workbook[sheet_name]
        supplier_record = supplier_records[supplier_name]
        for row in ws.iter_rows(min_row=2, values_only=True):
            barcode = _normalize_barcode(_cell(row, config["barcode_col"]))
            if not barcode:
                continue
            candidate = WorkbookFeedItem(
                id=None,
                supplier_id=supplier_record.id,
                supplier=supplier_record,
                supplier_sku=_clean_text(_cell(row, config["sku_col"])),
                barcode=barcode,
                product_name=_clean_text(_cell(row, config["name_col"])),
                price=_to_number_or_none(_cell(row, config["price_col"])),
                stock_quantity=_to_number_or_none(_cell(row, config["qty_col"])) if config["qty_col"] is not None else None,
                stock_status=_clean_text(_cell(row, config["status_col"])) if config["status_col"] is not None else "",
                product_url=_clean_text(_cell(row, config["url_col"])) if config["url_col"] is not None else "",
                raw_json=json.dumps(
                    {
                        "supplier_name": supplier_name,
                        "sheet_name": sheet_name,
                        "barcode": barcode,
                        "supplier_sku": _clean_text(_cell(row, config["sku_col"])),
                        "product_name": _clean_text(_cell(row, config["name_col"])),
                    }
                ),
            )
            candidate_index.setdefault(barcode, []).append(candidate)

    return candidate_index, workbook_path.name


def _ensure_supplier_records(supplier_names: list[str]) -> dict[str, Supplier]:
    existing = {supplier.name: supplier for supplier in Supplier.query.filter(Supplier.name.in_(supplier_names)).all()}
    created = False
    for supplier_name in supplier_names:
        if supplier_name in existing:
            continue
        supplier = Supplier(name=supplier_name, code=supplier_name.lower().replace(" ", "_"), is_active=True)
        db.session.add(supplier)
        existing[supplier_name] = supplier
        created = True
    if created:
        db.session.commit()
    return existing


def _match_lines(lines: list[SalesOrderLine]) -> dict[str, Any]:
    workbook_candidates, _ = _load_latest_workbook_feed_candidate_index()
    results = []
    by_order: dict[int, list[SalesOrderLine]] = {}
    for line in lines:
        by_order.setdefault(line.sales_order_id, []).append(line)
    for order_lines in by_order.values():
        results.extend(_match_order_group(order_lines, workbook_candidates))
    db.session.commit()
    status_counts: dict[str, int] = {}
    for line in lines:
        status_counts[line.match_status] = status_counts.get(line.match_status, 0) + 1
    return {
        "processed_lines": len(lines),
        "status_counts": status_counts,
        "results": results,
    }


def _match_order_group(lines: list[SalesOrderLine], workbook_candidates: dict[str, list[WorkbookFeedItem]]) -> list[dict[str, Any]]:
    results: list[dict[str, Any]] = []
    pending_contexts: list[dict[str, Any]] = []
    supplier_coverage: dict[int, int] = {}
    selected_supplier_counts: dict[int, int] = {}

    for line in lines:
        context = _build_line_match_context(line, workbook_candidates)
        result_entry = {"line_id": line.id, "status": context["status"]}
        results.append(result_entry)
        context["result_entry"] = result_entry

        for candidate in context.get("candidates", []):
            supplier_coverage[candidate["supplier_id"]] = supplier_coverage.get(candidate["supplier_id"], 0) + 1

        resolution = context["resolution"]
        if resolution == "matched":
            selected_feed_item = context["selected_feed_item"]
            _apply_selected_feed_item(
                line,
                selected_feed_item,
                MATCH_STATUS_MATCHED,
                context["reason"],
                context["selected_by"],
            )
            selected_supplier_counts[selected_feed_item.supplier_id] = selected_supplier_counts.get(selected_feed_item.supplier_id, 0) + 1
            result_entry["status"] = line.match_status
            continue

        if resolution == "pending":
            pending_contexts.append(context)
            continue

        _clear_match_fields(line, context["status"], context["reason"], context["selected_by"])
        result_entry["status"] = line.match_status

    for context in pending_contexts:
        line = context["line"]
        candidates = context["candidates"]
        result_entry = context["result_entry"]
        best_score = None
        best_candidates: list[dict[str, Any]] = []
        for candidate in candidates:
            supplier_id = candidate["supplier_id"]
            score = (
                selected_supplier_counts.get(supplier_id, 0),
                supplier_coverage.get(supplier_id, 0),
                -candidate["price"],
            )
            if best_score is None or score > best_score:
                best_score = score
                best_candidates = [candidate]
            elif score == best_score:
                best_candidates.append(candidate)

        if len(best_candidates) > 1:
            supplier_names = ", ".join(sorted(candidate["supplier_name"] for candidate in best_candidates))
            cheapest_price = min(candidate["price"] for candidate in best_candidates)
            _clear_match_fields(
                line,
                MATCH_STATUS_NEEDS_REVIEW,
                f"Multiple suppliers are still tied after order-level grouping at {cheapest_price:.2f}: {supplier_names}.",
                "automatic_grouped",
            )
        else:
            selected = best_candidates[0]
            default_cheapest_supplier_id = context.get("default_cheapest_supplier_id")
            if default_cheapest_supplier_id and default_cheapest_supplier_id != selected["supplier_id"]:
                reason = (
                    f"Matched by barcode and grouped with {selected['supplier_name']} for this order. "
                    f"This supplier covers {supplier_coverage.get(selected['supplier_id'], 0)} line(s) in the order "
                    f"and was preferred over a cheaper single-line option to reduce split ordering."
                )
            else:
                reason = (
                    f"Matched by barcode and selected {selected['supplier_name']} at {selected['price']:.2f}. "
                    f"This supplier also covers {supplier_coverage.get(selected['supplier_id'], 0)} line(s) in the order."
                )
            if selected["availability"]["warning"]:
                reason = f"{reason} Availability warning: {selected['availability']['warning']}"
            _apply_selected_feed_item(
                line,
                selected["feed_item"],
                MATCH_STATUS_MATCHED,
                reason,
                "automatic_grouped",
            )
            selected_supplier_counts[selected["supplier_id"]] = selected_supplier_counts.get(selected["supplier_id"], 0) + 1
        result_entry["status"] = line.match_status

    return results


def _build_line_match_context(line: SalesOrderLine, workbook_candidates: dict[str, list[WorkbookFeedItem]]) -> dict[str, Any]:
    barcode = _normalize_barcode(line.barcode)
    product_code = _clean_text(line.product_code)

    if not barcode:
        return {
            "line": line,
            "resolution": "final",
            "status": MATCH_STATUS_MISSING_BARCODE,
            "reason": "Cin7 line is missing a barcode, so supplier matching cannot start.",
            "selected_by": "",
            "candidates": [],
        }

    manual_mapping = _find_manual_mapping(barcode, product_code)
    if manual_mapping:
        if manual_mapping.supplier_feed_item:
            return {
                "line": line,
                "resolution": "matched",
                "selected_feed_item": manual_mapping.supplier_feed_item,
                "reason": "Applied preferred manual mapping for this barcode or product code.",
                "selected_by": "manual_mapping",
                "status": MATCH_STATUS_MATCHED,
                "candidates": [],
            }
        return {
            "line": line,
            "resolution": "final",
            "status": MATCH_STATUS_NEEDS_MANUAL,
            "reason": "A manual mapping exists, but the linked supplier feed item is no longer available.",
            "selected_by": "manual_mapping",
            "candidates": [],
        }

    candidate_items = workbook_candidates.get(barcode, [])

    if not candidate_items:
        return {
            "line": line,
            "resolution": "final",
            "status": MATCH_STATUS_NO_SUPPLIER,
            "reason": "No supplier match was found in the latest WH SOH Update supplier feed files.",
            "selected_by": "automatic",
            "candidates": [],
        }

    available_items: list[tuple[SupplierFeedItem, dict[str, Any]]] = []
    for item in candidate_items:
        availability = _availability_state(item)
        if availability["available"]:
            available_items.append((item, availability))

    if not available_items:
        return {
            "line": line,
            "resolution": "final",
            "status": MATCH_STATUS_NO_AVAILABLE,
            "reason": "Matching supplier feed items exist, but all are unavailable or out of stock.",
            "selected_by": "automatic",
            "candidates": [],
        }

    best_by_supplier: dict[int, dict[str, Any]] = {}
    for item, availability in available_items:
        price = _resolved_price(item)
        if price is None:
            continue
        supplier_id = item.supplier_id
        existing = best_by_supplier.get(supplier_id)
        if existing is None or price < existing["price"]:
            best_by_supplier[supplier_id] = {
                "feed_item": item,
                "availability": availability,
                "price": price,
                "supplier_id": supplier_id,
                "supplier_name": item.supplier.name if item.supplier else "Unknown supplier",
            }

    candidates = list(best_by_supplier.values())
    if not candidates:
        return {
            "line": line,
            "resolution": "final",
            "status": MATCH_STATUS_NEEDS_REVIEW,
            "reason": "Supplier matches were found, but no usable price was available to choose the cheapest supplier.",
            "selected_by": "automatic",
            "candidates": [],
        }

    if len(candidates) == 1:
        selected = candidates[0]
        reason = f"Matched by barcode with the only available supplier {selected['supplier_name']} at {selected['price']:.2f}."
        if selected["availability"]["warning"]:
            reason = f"{reason} Availability warning: {selected['availability']['warning']}"
        return {
            "line": line,
            "resolution": "matched",
            "selected_feed_item": selected["feed_item"],
            "reason": reason,
            "selected_by": "automatic",
            "status": MATCH_STATUS_MATCHED,
            "candidates": candidates,
        }

    cheapest_price = min(candidate["price"] for candidate in candidates)
    cheapest_candidates = [candidate for candidate in candidates if candidate["price"] == cheapest_price]
    if len(cheapest_candidates) == 1:
        selected = cheapest_candidates[0]
        return {
            "line": line,
            "resolution": "pending",
            "status": MATCH_STATUS_MATCHED,
            "selected_by": "automatic_grouped",
            "reason": "",
            "candidates": candidates,
            "default_cheapest_supplier_id": selected["supplier_id"],
            "default_cheapest_price": selected["price"],
        }

    return {
        "line": line,
        "resolution": "pending",
        "status": MATCH_STATUS_NEEDS_REVIEW,
        "selected_by": "automatic_grouped",
        "reason": "",
        "candidates": candidates,
        "default_cheapest_supplier_id": None,
        "default_cheapest_price": cheapest_price,
    }


def _find_manual_mapping(barcode: str, product_code: str) -> ManualMapping | None:
    filters = []
    if barcode:
        filters.append(ManualMapping.barcode == barcode)
    if product_code:
        filters.append(ManualMapping.product_code == product_code)
    if not filters:
        return None
    return ManualMapping.query.filter(or_(*filters)).order_by(ManualMapping.updated_at.desc()).first()


def _apply_selected_feed_item(
    line: SalesOrderLine,
    feed_item: SupplierFeedItem,
    status: str,
    reason: str,
    selected_by: str,
) -> None:
    line.matched_supplier_id = feed_item.supplier_id
    line.matched_supplier_feed_item_id = feed_item.id
    line.matched_supplier_sku = _clean_text(feed_item.supplier_sku)
    line.matched_supplier_price = _resolved_price(feed_item)
    line.match_status = status
    line.match_reason = reason
    line.selected_by = selected_by
    line.matched_at = datetime.utcnow()


def _clear_match_fields(line: SalesOrderLine, status: str, reason: str, selected_by: str) -> None:
    line.matched_supplier_id = None
    line.matched_supplier_feed_item_id = None
    line.matched_supplier_sku = ""
    line.matched_supplier_price = None
    line.match_status = status
    line.match_reason = reason
    line.selected_by = selected_by
    line.matched_at = datetime.utcnow() if selected_by else None


def _availability_state(feed_item: SupplierFeedItem) -> dict[str, Any]:
    quantity = _resolved_stock_quantity(feed_item)
    stock_status = _clean_text(_resolved_stock_status(feed_item)).lower()

    unavailable_tokens = ("out of stock", "unavailable", "no", "false")
    available_tokens = ("available", "in stock", "yes", "true")

    if quantity is not None:
        if quantity > 0:
            warning = ""
            if stock_status and not any(token in stock_status for token in available_tokens):
                warning = f"Stock quantity is {quantity}, but stock status is '{stock_status}'."
            return {"available": True, "warning": warning, "stock_status": stock_status, "stock_quantity": quantity}
        if quantity == 0:
            return {"available": False, "warning": "", "stock_status": stock_status, "stock_quantity": quantity}

    if stock_status:
        if any(token in stock_status for token in unavailable_tokens):
            return {"available": False, "warning": "", "stock_status": stock_status, "stock_quantity": quantity}
        if any(token in stock_status for token in available_tokens):
            return {"available": True, "warning": "", "stock_status": stock_status, "stock_quantity": quantity}
        return {
            "available": True,
            "warning": f"Stock status '{stock_status}' was unclear, so the supplier was kept available for review.",
            "stock_status": stock_status,
            "stock_quantity": quantity,
        }

    return {
        "available": True,
        "warning": "No stock status was provided, so the supplier was kept available for review.",
        "stock_status": stock_status,
        "stock_quantity": quantity,
    }


def _resolved_price(feed_item: SupplierFeedItem) -> float | None:
    if feed_item.price is not None:
        return round(feed_item.price, 2)
    payload = _raw_json_dict(feed_item.raw_json)
    for key in ("price", "wholesale_price", "wholesalePrice", "cost", "unit_price", "unitPrice"):
        value = payload.get(key)
        numeric = _to_number_or_none(value)
        if numeric is not None:
            return round(numeric, 2)
    return None


def _resolved_stock_quantity(feed_item: SupplierFeedItem) -> float | None:
    if feed_item.stock_quantity is not None:
        return feed_item.stock_quantity
    payload = _raw_json_dict(feed_item.raw_json)
    for key in ("stock_quantity", "stockQuantity", "qty", "quantity", "available_qty", "availableQty", "stock"):
        numeric = _to_number_or_none(payload.get(key))
        if numeric is not None:
            return numeric
    return None


def _resolved_stock_status(feed_item: SupplierFeedItem) -> str:
    if feed_item.stock_status:
        return feed_item.stock_status
    payload = _raw_json_dict(feed_item.raw_json)
    for key in ("stock_status", "stockStatus", "availability", "available", "in_stock", "inStock"):
        text = _clean_text(payload.get(key))
        if text:
            return text
    return ""


def _raw_json_dict(raw_json: str | None) -> dict[str, Any]:
    if not raw_json:
        return {}
    try:
        payload = json.loads(raw_json)
    except json.JSONDecodeError:
        return {}
    return payload if isinstance(payload, dict) else {}


def _to_number_or_none(value: Any) -> float | None:
    if value in (None, "", '""'):
        return None
    try:
        return float(str(value).replace(",", "").replace("$", "").strip())
    except ValueError:
        return None


def _attach_order_match_counts(order: SalesOrder) -> None:
    counts: dict[str, int] = {}
    for line in order.lines:
        counts[line.match_status] = counts.get(line.match_status, 0) + 1
    order.total_line_count = len(order.lines)
    order.matched_line_count = counts.get(MATCH_STATUS_MATCHED, 0)
    order.manual_review_line_count = counts.get(MATCH_STATUS_NEEDS_REVIEW, 0) + counts.get(MATCH_STATUS_NEEDS_MANUAL, 0)
    order.missing_barcode_line_count = counts.get(MATCH_STATUS_MISSING_BARCODE, 0)
    order.no_supplier_match_line_count = counts.get(MATCH_STATUS_NO_SUPPLIER, 0)
    order.no_available_supplier_line_count = counts.get(MATCH_STATUS_NO_AVAILABLE, 0)


def _preview_line(line: SalesOrderLine) -> dict[str, Any]:
    return {
        "cin7_line_id": line.cin7_line_id or "",
        "product_code": line.product_code or "",
        "product_name": line.product_name or "",
        "barcode": line.barcode or "",
        "quantity": line.quantity,
        "supplier_name": line.matched_supplier.name if line.matched_supplier else "",
        "supplier_sku": line.matched_supplier_sku or "",
    }
    order.status_counts = counts


def _line_status_totals() -> dict[str, int]:
    counts: dict[str, int] = {}
    rows = db.session.query(SalesOrderLine.match_status, db.func.count(SalesOrderLine.id)).group_by(SalesOrderLine.match_status).all()
    for status, count in rows:
        counts[status or MATCH_STATUS_UNMATCHED] = count
    return counts


def _filtered_lines(lines: list[SalesOrderLine], status_filter: str | None) -> list[SalesOrderLine]:
    if not status_filter:
        return list(lines)
    return [line for line in lines if line.match_status == status_filter]


def _upsert_sales_order(raw_order: dict[str, Any], shopify_meta: dict[str, Any]) -> tuple[SalesOrder, int]:
    cin7_order_id = _clean_text(
        raw_order.get("id")
        or raw_order.get("salesOrderId")
        or raw_order.get("orderId")
        or raw_order.get("reference")
        or raw_order.get("orderNo")
    )
    if not cin7_order_id:
        raise ValueError("Cin7 order did not include a stable ID/reference.")

    order = SalesOrder.query.filter_by(cin7_order_id=cin7_order_id).first()
    if not order:
        order = SalesOrder(cin7_order_id=cin7_order_id)
        db.session.add(order)

    order.cin7_reference = _clean_text(raw_order.get("reference") or raw_order.get("orderNo"))
    order.shopify_external_id = shopify_meta["external_id"]
    order.customer_name = _extract_customer_name(raw_order)
    order.customer_email = _extract_customer_email(raw_order)
    order.customer_phone = _extract_customer_phone(raw_order)
    order.delivery_address = _extract_delivery_address(raw_order)
    order.is_archived = _should_auto_archive(raw_order)
    order.archived_reason = "International order auto-archived." if order.is_archived else ""
    order.archived_at = datetime.utcnow() if order.is_archived else None
    order.stage = _clean_text(raw_order.get("stage"))
    order.status = _clean_text(raw_order.get("status"))
    order.is_approved = bool(raw_order.get("isApproved"))
    order.raw_json = json.dumps(raw_order, indent=2, sort_keys=True, default=str)

    # Save the raw order first, then replace parsed lines.
    db.session.flush()
    SalesOrderLine.query.filter_by(sales_order_id=order.id).delete()

    line_items = _extract_line_items(raw_order)
    for raw_line in line_items:
        line = SalesOrderLine(
            sales_order_id=order.id,
            cin7_line_id=_clean_text(raw_line.get("id") or raw_line.get("lineId") or raw_line.get("salesOrderLineId")),
            cin7_transaction_id=_clean_text(
                raw_line.get("transactionId") or raw_line.get("transactionID") or raw_line.get("transaction_id")
            ),
            product_code=_extract_product_code(raw_line),
            product_name=_extract_product_name(raw_line),
            barcode=_extract_barcode(raw_line, raw_order),
            quantity=_to_number(raw_line.get("qty") or raw_line.get("quantity") or raw_line.get("orderQty")),
            original_line_json=json.dumps(raw_line, indent=2, sort_keys=True, default=str),
            match_status=MATCH_STATUS_UNMATCHED,
        )
        db.session.add(line)

    db.session.commit()
    return order, len(line_items)


def _extract_line_items(raw_order: dict[str, Any]) -> list[dict[str, Any]]:
    line_items = raw_order.get("lineItems") or raw_order.get("items") or raw_order.get("orderLines") or []
    if isinstance(line_items, list):
        return [item for item in line_items if isinstance(item, dict)]
    return []


def _extract_shopify_metadata(raw_order: dict[str, Any]) -> dict[str, Any]:
    flattened = list(_walk_pairs(raw_order))
    external_id = ""
    is_shopify_related = False

    for key_path, value in flattened:
        normalized_key = key_path.lower()
        text_value = _clean_text(value)
        if not external_id and any(
            token in normalized_key
            for token in ("externalid", "externalorderid", "integrationreference", "marketplacereference", "shopifyorder")
        ):
            external_id = text_value
        if "shopify" in normalized_key or "shopify" in text_value.lower():
            is_shopify_related = True
        if not external_id and "shopify" in normalized_key and text_value:
            external_id = text_value

    return {
        "is_shopify_related": is_shopify_related,
        "external_id": external_id,
    }


def _is_processing_candidate(raw_order: dict[str, Any]) -> bool:
    stage = _clean_text(raw_order.get("stage")).lower()
    status = _clean_text(raw_order.get("status")).lower()
    is_approved = raw_order.get("isApproved")
    is_void = bool(raw_order.get("isVoid"))

    if is_void:
        return False
    if stage and stage != "processing":
        return False
    if status and not any(token in status for token in ("open", "approved", "processing")):
        return False
    if is_approved is not None and not bool(is_approved):
        return False
    return True


def _extract_customer_name(raw_order: dict[str, Any]) -> str:
    candidates = [
        " ".join(part for part in [_clean_text(raw_order.get("deliveryFirstName")), _clean_text(raw_order.get("deliveryLastName"))] if part).strip(),
        " ".join(part for part in [_clean_text(raw_order.get("customerFirstName")), _clean_text(raw_order.get("customerLastName"))] if part).strip(),
        " ".join(part for part in [_clean_text(raw_order.get("firstName")), _clean_text(raw_order.get("lastName"))] if part).strip(),
        _clean_text(raw_order.get("customerName")),
    ]
    return next((candidate for candidate in candidates if candidate), "")


def _extract_delivery_address(raw_order: dict[str, Any]) -> str:
    parts = [
        _clean_text(raw_order.get("deliveryAddress1")),
        _clean_text(raw_order.get("deliveryAddress2")),
        _clean_text(raw_order.get("deliveryCity")),
        _clean_text(raw_order.get("deliveryState")),
        _clean_text(raw_order.get("deliveryPostalCode")),
        _clean_text(raw_order.get("deliveryCountry")),
    ]
    return ", ".join(part for part in parts if part)


def _should_auto_archive(raw_order: dict[str, Any]) -> bool:
    country = _clean_text(raw_order.get("deliveryCountry")).lower()
    return bool(country and country not in {"australia", "au"})


def _extract_customer_email(raw_order: dict[str, Any]) -> str:
    return _clean_text(
        raw_order.get("email")
        or raw_order.get("customerEmail")
        or raw_order.get("deliveryEmail")
        or raw_order.get("billingEmail")
    )


def _extract_customer_phone(raw_order: dict[str, Any]) -> str:
    return _clean_text(
        raw_order.get("mobile")
        or raw_order.get("phone")
        or raw_order.get("telephone")
        or raw_order.get("customerPhone")
        or raw_order.get("deliveryPhone")
    )


def _extract_product_code(raw_line: dict[str, Any]) -> str:
    return _clean_text(
        raw_line.get("code")
        or raw_line.get("productCode")
        or raw_line.get("sku")
        or raw_line.get("productSku")
        or raw_line.get("itemCode")
    )


def _extract_product_name(raw_line: dict[str, Any]) -> str:
    return _clean_text(
        raw_line.get("name")
        or raw_line.get("productName")
        or raw_line.get("description")
        or raw_line.get("itemName")
        or raw_line.get("title")
    )


def _extract_barcode(raw_line: dict[str, Any], raw_order: dict[str, Any]) -> str:
    # Cin7 barcode field names vary. Preserve whatever is available and let later phases refine the exact key map.
    line_candidates = [
        raw_line.get("barcode"),
        raw_line.get("barCode"),
        raw_line.get("ean"),
        raw_line.get("upc"),
        raw_line.get("productBarcode"),
    ]
    for candidate in line_candidates:
        text = _clean_text(candidate)
        if text:
            return text

    product_blob = raw_line.get("product") if isinstance(raw_line.get("product"), dict) else {}
    for key in ("barcode", "barCode", "ean", "upc"):
        text = _clean_text(product_blob.get(key))
        if text:
            return text

    # Fallback only if order-level product blobs surface barcode-like fields in future payloads.
    for key_path, value in _walk_pairs(raw_order):
        normalized_key = key_path.lower()
        if any(token in normalized_key for token in ("barcode", "barcode", "ean", "upc")):
            text = _clean_text(value)
            if text:
                return text
    return ""


def _walk_pairs(value: Any, prefix: str = ""):
    if isinstance(value, dict):
        for key, nested_value in value.items():
            key_path = f"{prefix}.{key}" if prefix else str(key)
            yield from _walk_pairs(nested_value, key_path)
    elif isinstance(value, list):
        for index, nested_value in enumerate(value):
            key_path = f"{prefix}[{index}]"
            yield from _walk_pairs(nested_value, key_path)
    else:
        yield prefix, value


def _log_action(action_name: str, level: str, message: str, details: dict[str, Any] | None = None) -> None:
    entry = ActionLog(
        action_name=action_name,
        level=level,
        message=message,
        details_json=json.dumps(details or {}, indent=2, sort_keys=True, default=str),
    )
    db.session.add(entry)
    db.session.commit()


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


def _parse_retry_after(value: str) -> int | None:
    if not value:
        return None
    try:
        parsed = int(float(value))
    except ValueError:
        return None
    return max(parsed, 1)


def _to_number(value: Any) -> float:
    if value in (None, "", '""'):
        return 0.0
    try:
        return float(str(value).replace(",", "").strip())
    except ValueError:
        return 0.0


def _clean_text(value: Any) -> str:
    if value is None:
        return ""
    return str(value).strip()


def _normalize_barcode(value: Any) -> str:
    text = _clean_text(value)
    if not text:
        return ""
    if text.endswith(".0"):
        text = text[:-2]
    if text.isdigit():
        return text.lstrip("0") or "0"
    return text


def _cell(row: Any, index: int) -> Any:
    if index < len(row):
        return row[index]
    return None
