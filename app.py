from __future__ import annotations

import os
import csv
import uuid
from pathlib import Path

from dotenv import load_dotenv
from flask import Flask, abort, jsonify, redirect, render_template, request, send_file, url_for

from bin_location_helper_logic import (
    build_preview as build_bin_location_preview,
    context as bin_location_context,
    generated_file_path as bin_location_file_path,
    send_adjustments_and_build_text,
)
from cin7_adjustments_logic import (
    app2_settings,
    build_preview,
    google_sheet_context,
    log_file_path,
    send_preview_to_cin7,
)
from dropship_orders_logic import (
    build_gmail_authorization_url,
    clear_dropship_workspace,
    complete_gmail_oauth,
    create_gmail_draft,
    dropship_context,
    mark_draft_sent,
    prepare_draft_links,
    send_multiple_gmail_messages,
    send_gmail_message,
    sync_processing_orders,
)
from health_check import build_health_report, test_supplier_download
from history_store import load_history, recent_runs_for, record_run
from pp_code_lookup_logic import lookup_codes, pp_lookup_context
from products_sold_jobs import (
    job_status as products_sold_job_status,
    load_job_result as load_products_sold_result,
    start_products_sold_job,
)
from report_logic import build_workbook, compare_with_sample, excluded_codes, generate_report_with_diagnostics, workbook_to_bytes
from settings_store import products_sold_product_export_path, settings_context, update_settings_from_form
from supplier_automation_logic import (
    approve_supplier_group,
    automation_config_context,
    automation_docs_context,
    get_supplier_group_or_404,
    launch_supplier_automation,
    launch_supplier_config_test,
    mark_cart_prepared,
    mark_supplier_group_ordered,
    save_supplier_automation_config,
    supplier_group_context_with_search,
    sync_supplier_order_groups,
)
from supplier_orders_logic import (
    apply_manual_override,
    archive_sales_order,
    build_split_preview,
    clear_supplier_order_workspace,
    fetch_and_store_supplier_orders,
    get_sales_order_line_or_404,
    get_supplier_order_or_404,
    match_all_open_sales_order_lines,
    match_order_lines,
    rematch_sales_order_line,
    search_supplier_feed_items,
    supplier_orders_context,
    validate_supplier_order_api_credentials,
)
from supplier_orders_models import db, ensure_supplier_orders_schema
from supplier_download_logic import (
    download_supplier_file,
    generated_file_path as supplier_download_file_path,
    supplier_download_context,
)
from supplier_sync_jobs import (
    job_status as supplier_sync_job_status,
    load_job_result as load_supplier_sync_result,
    start_dropship_sync_job,
    start_supplier_fetch_job,
)
from warehouse_update_logic import (
    build_warehouse_adjustment_preview,
    generated_file_path,
    save_current_stock_file,
    send_warehouse_adjustments,
    warehouse_context,
)
from warehouse_generation_jobs import job_status as warehouse_job_status, load_generation_result, start_generation_job
from warehouse_send_jobs import job_status as warehouse_send_job_status, load_job_result as load_warehouse_send_result, start_send_job


BASE_DIR = Path(__file__).resolve().parent
GENERATED_DIR = BASE_DIR / "generated"
GENERATED_DIR.mkdir(exist_ok=True)
load_dotenv(BASE_DIR / ".env")

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 128 * 1024 * 1024
app.config["MAX_FORM_MEMORY_SIZE"] = 10 * 1024 * 1024
app.config["SQLALCHEMY_DATABASE_URI"] = os.environ.get("DATABASE_URL", f"sqlite:///{BASE_DIR / 'data' / 'supplier_orders.db'}")
app.config["SQLALCHEMY_TRACK_MODIFICATIONS"] = False
db.init_app(app)
with app.app_context():
    db.create_all()
    ensure_supplier_orders_schema()


def render_products_sold(**context):
    defaults = {
        "excluded_codes": sorted(excluded_codes()),
        "recent_runs": recent_runs_for("Products Sold"),
    }
    defaults.update(context)
    return render_template("products_sold.html", **defaults)


def render_adjustments(**context):
    app_settings = app2_settings()
    defaults = {
        "sheet": google_sheet_context(),
        "default_branch_name": app_settings["default_branch_name"],
        "default_adjustment_reason": app_settings["default_adjustment_reason"],
        "recent_runs": recent_runs_for("Cin7 DVD Adjustments"),
    }
    defaults.update(context)
    return render_template("cin7_adjustments.html", **defaults)


def render_warehouse(**context):
    defaults = warehouse_context()
    defaults["recent_runs"] = recent_runs_for("Warehouse SOH Update")
    defaults.update(context)
    return render_template("warehouse_update.html", **defaults)


def render_settings(**context):
    defaults = settings_context()
    defaults["recent_runs"] = load_history(10)
    defaults.update(context)
    return render_template("settings.html", **defaults)


def render_pp_code_lookup(**context):
    defaults = pp_lookup_context()
    defaults["recent_runs"] = recent_runs_for("PP Code Lookup")
    defaults.update(context)
    return render_template("pp_code_lookup.html", **defaults)


def render_dropship_orders(**context):
    defaults = dropship_context()
    defaults["recent_runs"] = recent_runs_for("Dropship Orders")
    defaults.update(context)
    return render_template("dropship_orders.html", **defaults)


def render_bin_location_helper(**context):
    defaults = bin_location_context()
    defaults["recent_runs"] = recent_runs_for("Bin Location Helper")
    defaults.update(context)
    return render_template("bin_location_helper.html", **defaults)


def render_supplier_download(**context):
    defaults = supplier_download_context()
    defaults["recent_runs"] = recent_runs_for("Supplier File Download")
    defaults.update(context)
    return render_template("supplier_download.html", **defaults)


def render_supplier_orders(**context):
    defaults = supplier_orders_context(context.pop("status_filter", None))
    defaults["recent_runs"] = recent_runs_for("Supplier Ordering Dashboard")
    defaults.update(context)
    return render_template("supplier_orders_dashboard.html", **defaults)


def render_supplier_groups(**context):
    defaults = supplier_group_context_with_search(
        status_filter=context.pop("status_filter", None),
        search_query=context.pop("search_query", None),
    )
    defaults["recent_runs"] = recent_runs_for("Supplier Ordering Automation")
    defaults.update(context)
    return render_template("supplier_order_groups.html", **defaults)


def render_supplier_automation_configs(**context):
    defaults = automation_config_context()
    defaults["recent_runs"] = recent_runs_for("Supplier Ordering Automation")
    defaults.update(context)
    return render_template("supplier_automation_configs.html", **defaults)


def _is_background_request() -> bool:
    return request.headers.get("X-Requested-With", "").lower() == "xmlhttprequest"


@app.get("/")
def dashboard():
    return render_template("dashboard.html", recent_runs=load_history(6))


@app.get("/health")
def health():
    return render_template("health.html", report=build_health_report(), recent_runs=load_history(8))


@app.post("/health/test-supplier/<supplier_key>")
def health_test_supplier(supplier_key: str):
    try:
        test_result = test_supplier_download(supplier_key)
    except Exception as exc:  # noqa: BLE001
        record_run("Health Check", "Failed", f"{supplier_key.title()} supplier download test failed.", {"error": str(exc)})
        return render_template("health.html", report=build_health_report(), errors=[str(exc)], recent_runs=load_history(8)), 400
    record_run(
        "Health Check",
        "Success",
        f"{supplier_key.title()} supplier download test succeeded.",
        {"size_bytes": test_result["result"]["size_bytes"], "filename": test_result["filename"]},
    )
    return render_template("health.html", report=build_health_report(), supplier_test=test_result["result"], recent_runs=load_history(8))


@app.get("/settings")
def settings():
    return render_settings()


@app.post("/settings")
def save_settings():
    try:
        update_settings_from_form(request.form, request.files)
    except Exception as exc:  # noqa: BLE001
        record_run("Settings", "Failed", "Settings were not saved.", {"error": str(exc)})
        return render_settings(errors=[str(exc)]), 400
    record_run("Settings", "Success", "Settings saved successfully.")
    return render_settings(success_message="Settings saved successfully.")


@app.get("/products-sold")
def products_sold():
    return render_products_sold()


@app.get("/pp-code-lookup")
def pp_code_lookup():
    return render_pp_code_lookup()


@app.get("/dropship-orders")
def dropship_orders():
    return render_dropship_orders()


@app.post("/dropship-orders/sync")
def dropship_orders_sync():
    if _is_background_request():
        try:
            job_id = start_dropship_sync_job(app)
        except Exception as exc:  # noqa: BLE001
            return jsonify({"error": str(exc), "errors": [str(exc)]}), 400
        return jsonify(
            {
                "job_id": job_id,
                "status_url": url_for("dropship_orders_sync_status", job_id=job_id),
            }
        )
    try:
        sync_result = sync_processing_orders()
    except Exception as exc:  # noqa: BLE001
        record_run("Dropship Orders", "Failed", "Cin7 dropship sync failed.", {"error": str(exc)})
        return render_dropship_orders(errors=[str(exc)]), 400
    record_run(
        "Dropship Orders",
        "Success",
        f"Built {sync_result['order_count']} dropship orders and {sync_result['supplier_draft_count']} supplier drafts from local supplier orders.",
        {"order_count": sync_result["order_count"], "supplier_draft_count": sync_result["supplier_draft_count"]},
    )
    return render_dropship_orders(sync_result=sync_result, orders=sync_result["orders"], drafts=sync_result["drafts"])


@app.get("/dropship-orders/sync/status/<job_id>")
def dropship_orders_sync_status(job_id: str):
    try:
        status = supplier_sync_job_status(job_id)
    except Exception as exc:  # noqa: BLE001
        return jsonify({"error": str(exc)}), 404
    payload = dict(status)
    if status.get("status") == "completed":
        payload["result_url"] = url_for("dropship_orders_sync_result", job_id=job_id)
    return jsonify(payload)


@app.get("/dropship-orders/sync/result/<job_id>")
def dropship_orders_sync_result(job_id: str):
    try:
        result = load_supplier_sync_result(job_id)
    except Exception as exc:  # noqa: BLE001
        return render_dropship_orders(errors=[str(exc)]), 404
    sync_result = dict(result["summary"])
    record_run(
        "Dropship Orders",
        "Success",
        f"Built {sync_result['order_count']} dropship orders and {sync_result['supplier_draft_count']} supplier drafts from local supplier orders.",
        {"order_count": sync_result["order_count"], "supplier_draft_count": sync_result["supplier_draft_count"]},
    )
    return render_dropship_orders(sync_result=sync_result, orders=sync_result["orders"], drafts=sync_result["drafts"])


@app.post("/dropship-orders/clear")
def dropship_orders_clear():
    try:
        supplier_summary = clear_supplier_order_workspace()
        dropship_summary = clear_dropship_workspace()
    except Exception as exc:  # noqa: BLE001
        record_run("Dropship Orders", "Failed", "Could not clear dropship workspace.", {"error": str(exc)})
        return render_dropship_orders(errors=[str(exc)]), 400
    summary = {
        "supplier": supplier_summary,
        "dropship": dropship_summary,
    }
    record_run("Dropship Orders", "Success", "Cleared dropship and supplier-order workspace.", summary)
    return render_dropship_orders(success_message="Cleared the dropship and supplier-order lists. Fetch fresh Cin7 orders when ready.")


@app.post("/dropship-orders/prepare-drafts")
def dropship_orders_prepare_drafts():
    try:
        draft_result = prepare_draft_links()
    except Exception as exc:  # noqa: BLE001
        record_run("Dropship Orders", "Failed", "Dropship draft preparation failed.", {"error": str(exc)})
        return render_dropship_orders(errors=[str(exc)]), 400
    record_run(
        "Dropship Orders",
        "Success",
        f"Prepared {draft_result['draft_count']} Gmail compose drafts.",
        {"draft_count": draft_result["draft_count"]},
    )
    return render_dropship_orders(draft_result=draft_result, drafts=draft_result["drafts"], orders=draft_result["orders"])


@app.get("/dropship-orders/gmail/connect")
def dropship_orders_gmail_connect():
    try:
        authorization_url = build_gmail_authorization_url(url_for("dropship_orders_gmail_callback", _external=True))
    except Exception as exc:  # noqa: BLE001
        record_run("Dropship Orders", "Failed", "Could not start Gmail connection.", {"error": str(exc)})
        return render_dropship_orders(errors=[str(exc)]), 400
    return redirect(authorization_url)


@app.get("/dropship-orders/gmail/callback")
def dropship_orders_gmail_callback():
    try:
        complete_gmail_oauth(
            request.args.get("code", ""),
            request.args.get("state", ""),
            url_for("dropship_orders_gmail_callback", _external=True),
        )
    except Exception as exc:  # noqa: BLE001
        record_run("Dropship Orders", "Failed", "Gmail connection failed.", {"error": str(exc)})
        return render_dropship_orders(errors=[str(exc)]), 400
    record_run("Dropship Orders", "Success", "Gmail connected successfully.")
    return render_dropship_orders(success_message="Gmail connected successfully. You can now create drafts or send emails in-app.")


@app.post("/dropship-orders/create-gmail-draft")
def dropship_orders_create_gmail_draft():
    supplier_key = request.form.get("supplier_key", "")
    try:
        draft_result = create_gmail_draft(supplier_key)
    except Exception as exc:  # noqa: BLE001
        record_run("Dropship Orders", "Failed", "Could not create Gmail draft.", {"error": str(exc), "supplier_key": supplier_key})
        return render_dropship_orders(errors=[str(exc)]), 400
    record_run(
        "Dropship Orders",
        "Success",
        f"Created Gmail draft for {draft_result['reference']} and {draft_result['supplier_name']}.",
        {"supplier_key": supplier_key, "draft_id": draft_result["draft_id"]},
    )
    return render_dropship_orders(
        drafts=draft_result["remaining_drafts"],
        draft_history=draft_result["draft_history"],
        success_message=f"Created Gmail draft for {draft_result['reference']} and {draft_result['supplier_name']}.",
    )


@app.post("/dropship-orders/send-email")
def dropship_orders_send_email():
    supplier_key = request.form.get("supplier_key", "")
    try:
        sent_result = send_gmail_message(supplier_key)
    except Exception as exc:  # noqa: BLE001
        record_run("Dropship Orders", "Failed", "Could not send dropship email.", {"error": str(exc), "supplier_key": supplier_key})
        return render_dropship_orders(errors=[str(exc)]), 400
    record_run(
        "Dropship Orders",
        "Success",
        f"Sent dropship email for {sent_result['sent_reference']} and {sent_result['sent_supplier_name']}.",
        {"supplier_key": supplier_key},
    )
    return render_dropship_orders(
        drafts=sent_result["remaining_drafts"],
        draft_history=sent_result["draft_history"],
        success_message=f"Sent dropship email for {sent_result['sent_reference']} and {sent_result['sent_supplier_name']}.",
    )


@app.post("/dropship-orders/send-selected")
def dropship_orders_send_selected():
    supplier_keys = request.form.getlist("supplier_keys")
    try:
        sent_result = send_multiple_gmail_messages(supplier_keys)
    except Exception as exc:  # noqa: BLE001
        record_run("Dropship Orders", "Failed", "Could not send selected dropship emails.", {"error": str(exc), "supplier_keys": supplier_keys})
        return render_dropship_orders(errors=[str(exc)]), 400
    record_run(
        "Dropship Orders",
        "Success",
        f"Sent {sent_result['sent_count']} selected dropship emails.",
        {"supplier_keys": supplier_keys, "sent_refs": sent_result["sent_refs"]},
    )
    sent_summary = ", ".join(sent_result["sent_refs"][:3])
    if len(sent_result["sent_refs"]) > 3:
        sent_summary += f", and {len(sent_result['sent_refs']) - 3} more"
    success_message = f"Sent {sent_result['sent_count']} selected dropship emails."
    if sent_summary:
        success_message += f" {sent_summary}."
    return render_dropship_orders(
        drafts=sent_result["remaining_drafts"],
        draft_history=sent_result["draft_history"],
        success_message=success_message,
    )


@app.post("/dropship-orders/mark-sent")
def dropship_orders_mark_sent():
    supplier_key = request.form.get("supplier_key", "")
    try:
        sent_result = mark_draft_sent(supplier_key)
    except Exception as exc:  # noqa: BLE001
        record_run("Dropship Orders", "Failed", "Could not mark draft as sent.", {"error": str(exc), "supplier_key": supplier_key})
        return render_dropship_orders(errors=[str(exc)]), 400
    record_run(
        "Dropship Orders",
        "Success",
        f"Marked {sent_result['sent_reference']} for {sent_result['sent_supplier_name']} as sent.",
        {"supplier_key": supplier_key},
    )
    return render_dropship_orders(
        drafts=sent_result["remaining_drafts"],
        draft_history=sent_result["draft_history"],
        success_message=f"Marked {sent_result['sent_reference']} for {sent_result['sent_supplier_name']} as sent.",
    )


@app.post("/pp-code-lookup/run")
def pp_code_lookup_run():
    query_text = request.form.get("query_text", "")

    errors = []
    if not query_text.strip():
        errors.append("Enter at least one SKU or barcode.")

    if errors:
        return render_pp_code_lookup(errors=errors, form=request.form), 400

    try:
        results, diagnostics = lookup_codes(query_text)
    except Exception as exc:  # noqa: BLE001
        record_run("PP Code Lookup", "Failed", "Lookup failed.", {"error": str(exc)})
        return render_pp_code_lookup(errors=[str(exc)], form=request.form), 400
    record_run(
        "PP Code Lookup",
        "Success",
        f"Looked up {diagnostics['query_count']} queries with {diagnostics['matched_queries']} matched.",
        diagnostics,
    )
    output_name = f"pp-code-lookup-{uuid.uuid4().hex[:8]}.csv"
    output_path = GENERATED_DIR / output_name
    with output_path.open("w", newline="", encoding="utf-8") as handle:
        writer = csv.DictWriter(handle, fieldnames=["query", "match_type", "sku", "barcode", "product_name", "pp_code", "status"])
        writer.writeheader()
        writer.writerows(results)

    return render_pp_code_lookup(
        results=results,
        diagnostics=diagnostics,
        download_url=url_for("download_pp_code_lookup", filename=output_name),
        form=request.form,
    )


@app.get("/pp-code-lookup/download/<filename>")
def download_pp_code_lookup(filename: str):
    file_path = GENERATED_DIR / filename
    if not file_path.exists():
        abort(404)
    return send_file(file_path, as_attachment=True, download_name=filename, mimetype="text/csv")


@app.get("/bin-location-helper")
def bin_location_helper():
    return render_bin_location_helper()


@app.get("/supplier-download")
def supplier_download():
    return render_supplier_download()


@app.get("/supplier-orders")
def supplier_orders():
    return render_supplier_orders(status_filter=request.args.get("status_filter", "").strip() or None)


@app.post("/supplier-orders/fetch")
def supplier_orders_fetch():
    clear_existing = request.form.get("fetch_mode", "").strip() == "full_refresh"
    try:
        validate_supplier_order_api_credentials()
    except Exception as exc:  # noqa: BLE001
        record_run("Supplier Ordering Dashboard", "Failed", "Cin7 supplier-order API credential check failed.", {"error": str(exc)})
        if _is_background_request():
            return jsonify({"error": str(exc), "errors": [str(exc)]}), 400
        return render_supplier_orders(errors=[str(exc)]), 400
    if _is_background_request():
        try:
            job_id = start_supplier_fetch_job(app, clear_existing=clear_existing)
        except Exception as exc:  # noqa: BLE001
            return jsonify({"error": str(exc), "errors": [str(exc)]}), 400
        return jsonify(
            {
                "job_id": job_id,
                "status_url": url_for("supplier_orders_fetch_status", job_id=job_id),
            }
    )
    try:
        summary = fetch_and_store_supplier_orders(clear_existing=clear_existing)
    except Exception as exc:  # noqa: BLE001
        record_run("Supplier Ordering Dashboard", "Failed", "Cin7 supplier-order fetch failed.", {"error": str(exc)})
        return render_supplier_orders(errors=[str(exc)]), 400
    fetch_label = "Fully refreshed" if summary.get("mode") == "full_refresh" else "Fetched"
    record_run(
        "Supplier Ordering Dashboard",
        "Success",
        f"{fetch_label} {summary['saved_orders']} Shopify-related supplier orders and {summary['saved_lines']} lines.",
        summary,
    )
    return render_supplier_orders(fetch_summary=summary)


@app.get("/supplier-orders/fetch/status/<job_id>")
def supplier_orders_fetch_status(job_id: str):
    try:
        status = supplier_sync_job_status(job_id)
    except Exception as exc:  # noqa: BLE001
        return jsonify({"error": str(exc)}), 404
    payload = dict(status)
    if status.get("status") == "completed":
        payload["result_url"] = url_for("supplier_orders_fetch_result", job_id=job_id)
    return jsonify(payload)


@app.get("/supplier-orders/fetch/result/<job_id>")
def supplier_orders_fetch_result(job_id: str):
    try:
        result = load_supplier_sync_result(job_id)
    except Exception as exc:  # noqa: BLE001
        return render_supplier_orders(errors=[str(exc)]), 404
    summary = dict(result["summary"])
    fetch_label = "Fully refreshed" if summary.get("mode") == "full_refresh" else "Fetched"
    record_run(
        "Supplier Ordering Dashboard",
        "Success",
        f"{fetch_label} {summary['saved_orders']} Shopify-related supplier orders and {summary['saved_lines']} lines.",
        summary,
    )
    return render_supplier_orders(fetch_summary=summary)


@app.post("/supplier-orders/clear")
def supplier_orders_clear():
    try:
        supplier_summary = clear_supplier_order_workspace()
        dropship_summary = clear_dropship_workspace()
    except Exception as exc:  # noqa: BLE001
        record_run("Supplier Ordering Dashboard", "Failed", "Could not clear supplier-order workspace.", {"error": str(exc)})
        return render_supplier_orders(errors=[str(exc)]), 400
    summary = {
        "supplier": supplier_summary,
        "dropship": dropship_summary,
    }
    record_run("Supplier Ordering Dashboard", "Success", "Cleared supplier-order and dropship workspace.", summary)
    return render_supplier_orders(success_message="Cleared the supplier-order and dropship lists. Fetch fresh Cin7 orders when ready.")


@app.post("/supplier-orders/match-all")
def supplier_orders_match_all():
    try:
        summary = match_all_open_sales_order_lines()
    except Exception as exc:  # noqa: BLE001
        record_run("Supplier Ordering Dashboard", "Failed", "Supplier line matching failed.", {"error": str(exc)})
        return render_supplier_orders(errors=[str(exc)]), 400
    record_run(
        "Supplier Ordering Dashboard",
        "Success",
        f"Matched {summary['processed_lines']} sales order lines.",
        summary,
    )
    return render_supplier_orders(
        match_summary=summary,
        success_message=f"Matched {summary['processed_lines']} sales order lines.",
    )


@app.get("/supplier-orders/<int:order_id>")
def supplier_orders_detail(order_id: int):
    try:
        order = get_supplier_order_or_404(order_id, request.args.get("status_filter", "").strip() or None)
    except Exception as exc:  # noqa: BLE001
        return render_supplier_orders(errors=[str(exc)]), 404
    return render_template(
        "supplier_orders_detail.html",
        order=order,
        recent_runs=recent_runs_for("Supplier Ordering Dashboard"),
        manual_search_results={},
        manual_search_queries={},
    )


@app.post("/supplier-orders/<int:order_id>/split-preview")
def supplier_orders_split_preview(order_id: int):
    selected_filter = request.form.get("status_filter", "").strip() or None
    try:
        order = get_supplier_order_or_404(order_id, selected_filter)
        split_preview = build_split_preview(order_id)
    except Exception as exc:  # noqa: BLE001
        return render_supplier_orders(errors=[str(exc)]), 400
    return render_template(
        "supplier_orders_detail.html",
        order=order,
        split_preview=split_preview,
        recent_runs=recent_runs_for("Supplier Ordering Dashboard"),
        manual_search_results={},
        manual_search_queries={},
    )


@app.post("/supplier-orders/<int:order_id>/match")
def supplier_orders_match_one(order_id: int):
    try:
        summary = match_order_lines(order_id)
        order = get_supplier_order_or_404(order_id)
    except Exception as exc:  # noqa: BLE001
        return render_supplier_orders(errors=[str(exc)]), 400
    record_run(
        "Supplier Ordering Dashboard",
        "Success",
        f"Matched {summary['processed_lines']} lines for {summary.get('order_reference') or order_id}.",
        summary,
    )
    return render_template(
        "supplier_orders_detail.html",
        order=order,
        recent_runs=recent_runs_for("Supplier Ordering Dashboard"),
        success_message=f"Matched {summary['processed_lines']} lines for {summary.get('order_reference') or order_id}.",
        manual_search_results={},
        manual_search_queries={},
    )


@app.post("/supplier-orders/<int:order_id>/archive")
def supplier_orders_archive(order_id: int):
    try:
        summary = archive_sales_order(order_id, request.form.get("archive_reason", ""))
    except Exception as exc:  # noqa: BLE001
        return render_supplier_orders(errors=[str(exc)]), 400
    record_run("Supplier Ordering Dashboard", "Success", f"Archived {summary['reference']} locally.", summary)
    return render_supplier_orders(success_message=f"Archived {summary['reference']} locally.")


@app.post("/supplier-orders/lines/<int:line_id>/rematch")
def supplier_orders_rematch_line(line_id: int):
    try:
        summary = rematch_sales_order_line(line_id)
        order = get_supplier_order_or_404(summary["order_id"])
    except Exception as exc:  # noqa: BLE001
        return render_supplier_orders(errors=[str(exc)]), 400
    record_run(
        "Supplier Ordering Dashboard",
        "Success",
        f"Rematched one line for {order.cin7_reference or 'order'}.",
        summary,
    )
    return render_template(
        "supplier_orders_detail.html",
        order=order,
        recent_runs=recent_runs_for("Supplier Ordering Dashboard"),
        success_message=f"Rematched one line for {order.cin7_reference or 'order'}.",
        manual_search_results={},
        manual_search_queries={},
    )


@app.post("/supplier-orders/lines/<int:line_id>/manual-search")
def supplier_orders_manual_search(line_id: int):
    query_text = request.form.get("manual_query", "")
    selected_filter = request.form.get("status_filter", "").strip() or None
    try:
        line = get_sales_order_line_or_404(line_id)
        order = get_supplier_order_or_404(line.sales_order_id, selected_filter)
        results = search_supplier_feed_items(query_text, line)
    except Exception as exc:  # noqa: BLE001
        return render_supplier_orders(errors=[str(exc)]), 400
    return render_template(
        "supplier_orders_detail.html",
        order=order,
        recent_runs=recent_runs_for("Supplier Ordering Dashboard"),
        manual_search_results={line_id: results},
        manual_search_queries={line_id: query_text},
    )


@app.post("/supplier-orders/lines/<int:line_id>/manual-override")
def supplier_orders_manual_override(line_id: int):
    selected_filter = request.form.get("status_filter", "").strip() or None
    notes = request.form.get("notes", "")
    try:
        feed_item_id = int(request.form.get("supplier_feed_item_id", "0"))
    except ValueError:
        feed_item_id = 0
    if not feed_item_id:
        return render_supplier_orders(errors=["Select a supplier feed item before saving the manual override."]), 400
    try:
        summary = apply_manual_override(line_id, feed_item_id, notes)
        order = get_supplier_order_or_404(summary["order_id"], selected_filter)
    except Exception as exc:  # noqa: BLE001
        return render_supplier_orders(errors=[str(exc)]), 400
    record_run(
        "Supplier Ordering Dashboard",
        "Success",
        f"Saved manual override for {order.cin7_reference or 'order'}.",
        summary,
    )
    return render_template(
        "supplier_orders_detail.html",
        order=order,
        recent_runs=recent_runs_for("Supplier Ordering Dashboard"),
        success_message=f"Saved manual override for {order.cin7_reference or 'order'}.",
        manual_search_results={},
        manual_search_queries={},
    )


@app.get("/supplier-orders/<int:order_id>/raw")
def supplier_orders_raw(order_id: int):
    try:
        order = get_supplier_order_or_404(order_id)
    except Exception as exc:  # noqa: BLE001
        return render_supplier_orders(errors=[str(exc)]), 404
    return render_template(
        "supplier_orders_raw.html",
        order=order,
        recent_runs=recent_runs_for("Supplier Ordering Dashboard"),
    )


@app.get("/supplier-orders/groups")
def supplier_order_groups():
    return render_supplier_groups(
        status_filter=request.args.get("status_filter", "").strip() or None,
        search_query=request.args.get("search_query", "").strip() or None,
    )


@app.post("/supplier-orders/groups/sync")
def supplier_order_groups_sync():
    try:
        summary = sync_supplier_order_groups()
    except Exception as exc:  # noqa: BLE001
        record_run("Supplier Ordering Automation", "Failed", "Supplier groups sync failed.", {"error": str(exc)})
        return render_supplier_groups(errors=[str(exc)]), 400
    record_run("Supplier Ordering Automation", "Success", f"Synced {summary['group_count']} supplier groups.", summary)
    return render_supplier_groups(success_message=f"Synced {summary['group_count']} supplier groups.", sync_summary=summary)


@app.get("/supplier-orders/groups/<int:group_id>")
def supplier_order_group_detail(group_id: int):
    try:
        group = get_supplier_group_or_404(group_id)
    except Exception as exc:  # noqa: BLE001
        return render_supplier_groups(errors=[str(exc)]), 404
    return render_template(
        "supplier_order_group_detail.html",
        group=group,
        recent_runs=recent_runs_for("Supplier Ordering Automation"),
    )


@app.post("/supplier-orders/groups/<int:group_id>/approve")
def supplier_order_group_approve(group_id: int):
    try:
        summary = approve_supplier_group(group_id)
        group = get_supplier_group_or_404(group_id)
    except Exception as exc:  # noqa: BLE001
        return render_supplier_groups(errors=[str(exc)]), 400
    record_run("Supplier Ordering Automation", "Success", f"Approved supplier group for {summary['supplier']}.", summary)
    return render_template(
        "supplier_order_group_detail.html",
        group=group,
        recent_runs=recent_runs_for("Supplier Ordering Automation"),
        success_message="Supplier group approved.",
    )


@app.post("/supplier-orders/groups/<int:group_id>/automation/<action>")
def supplier_order_group_automation(group_id: int, action: str):
    try:
        launch_result = launch_supplier_automation(group_id, action)
        group = get_supplier_group_or_404(group_id)
    except Exception as exc:  # noqa: BLE001
        return render_supplier_groups(errors=[str(exc)]), 400
    record_run("Supplier Ordering Automation", "Success", f"Launched supplier automation action {action}.", launch_result)
    action_label = action.replace("-", " ")
    if launch_result.get("mode") == "queued":
        success_message = f"Queued {action_label} into the active supplier session."
    else:
        success_message = f"Started supplier session with {action_label}. Browser log: {launch_result['log_file']}"
    return render_template(
        "supplier_order_group_detail.html",
        group=group,
        recent_runs=recent_runs_for("Supplier Ordering Automation"),
        success_message=success_message,
    )


@app.post("/supplier-orders/groups/<int:group_id>/cart-prepared")
def supplier_order_group_cart_prepared(group_id: int):
    try:
        summary = mark_cart_prepared(group_id)
        group = get_supplier_group_or_404(group_id)
    except Exception as exc:  # noqa: BLE001
        return render_supplier_groups(errors=[str(exc)]), 400
    record_run("Supplier Ordering Automation", "Success", "Marked cart prepared.", summary)
    return render_template(
        "supplier_order_group_detail.html",
        group=group,
        recent_runs=recent_runs_for("Supplier Ordering Automation"),
        success_message="Marked cart prepared.",
    )


@app.post("/supplier-orders/groups/<int:group_id>/ordered")
def supplier_order_group_ordered(group_id: int):
    manual = request.form.get("manual", "") == "1"
    try:
        summary = mark_supplier_group_ordered(
            group_id,
            request.form.get("supplier_order_reference", ""),
            request.form.get("notes", ""),
            request.form.get("ordered_at", ""),
            manual=manual,
        )
        group = get_supplier_group_or_404(group_id)
    except Exception as exc:  # noqa: BLE001
        return render_supplier_groups(errors=[str(exc)]), 400
    record_run("Supplier Ordering Automation", "Success", "Marked supplier group ordered.", summary)
    return render_template(
        "supplier_order_group_detail.html",
        group=group,
        recent_runs=recent_runs_for("Supplier Ordering Automation"),
        success_message="Supplier group marked ordered.",
    )


@app.get("/supplier-orders/automation-configs")
def supplier_automation_configs():
    return render_supplier_automation_configs()


@app.post("/supplier-orders/automation-configs")
def supplier_automation_configs_save():
    try:
        summary = save_supplier_automation_config(request.form)
    except Exception as exc:  # noqa: BLE001
        record_run("Supplier Ordering Automation", "Failed", "Supplier automation config save failed.", {"error": str(exc)})
        return render_supplier_automation_configs(errors=[str(exc)]), 400
    record_run("Supplier Ordering Automation", "Success", "Supplier automation config saved.", summary)
    return render_supplier_automation_configs(success_message="Supplier automation config saved.")


@app.post("/supplier-orders/automation-configs/<int:config_id>/test/<action>")
def supplier_automation_configs_test(config_id: int, action: str):
    try:
        summary = launch_supplier_config_test(config_id, action)
    except Exception as exc:  # noqa: BLE001
        return render_supplier_automation_configs(errors=[str(exc)]), 400
    record_run("Supplier Ordering Automation", "Success", f"Launched config test {action}.", summary)
    return render_supplier_automation_configs(success_message=f"Launched config test {action}. Worker log: {summary['log_file']}")


@app.get("/supplier-orders/automation-docs")
def supplier_automation_docs():
    context = automation_docs_context()
    context["recent_runs"] = recent_runs_for("Supplier Ordering Automation")
    return render_template("supplier_automation_docs.html", **context)


@app.post("/supplier-download/run")
def supplier_download_run():
    try:
        result, filename = download_supplier_file(request.form)
    except Exception as exc:  # noqa: BLE001
        record_run("Supplier File Download", "Failed", "Supplier download failed.", {"error": str(exc)})
        return render_supplier_download(errors=[str(exc)], form=request.form), 400
    record_run(
        "Supplier File Download",
        "Success",
        f"Downloaded {result['label']} file.",
        result,
        [{"label": "Supplier File", "url": url_for("download_supplier_file_route", filename=filename)}],
    )

    return render_supplier_download(
        result=result,
        download_url=url_for("download_supplier_file_route", filename=filename),
        form=request.form,
    )


@app.get("/supplier-download/file/<filename>")
def download_supplier_file_route(filename: str):
    file_path = supplier_download_file_path(filename)
    if not file_path.exists():
        abort(404)
    return send_file(file_path, as_attachment=True, download_name=filename)


@app.post("/bin-location-helper/preview")
def bin_location_helper_preview():
    scanned_text = request.form.get("scanned_text", "")
    zone = request.form.get("zone", "")
    try:
        preview_id, rows, diagnostics = build_bin_location_preview(scanned_text, zone)
    except Exception as exc:  # noqa: BLE001
        record_run("Bin Location Helper", "Failed", "Scan preview failed.", {"error": str(exc)})
        return render_bin_location_helper(errors=[str(exc)], form=request.form), 400

    return render_bin_location_helper(
        preview_id=preview_id,
        rows=rows,
        processed_rows=[row for row in rows if row["status"] in {"Ready", "Needs Adjustment"}],
        missing_rows=[row for row in rows if row["status"] == "Missing Barcode"],
        row_count=len(rows),
        diagnostics=diagnostics,
        form=request.form,
    )


@app.post("/bin-location-helper/send")
def bin_location_helper_send():
    preview_id = request.form.get("preview_id", "").strip()
    if not preview_id:
        return render_bin_location_helper(errors=["Preview the scanned barcodes before creating adjustments."]), 400

    try:
        send_result, output_filename = send_adjustments_and_build_text(preview_id)
    except Exception as exc:  # noqa: BLE001
        record_run("Bin Location Helper", "Failed", "Zero-SOH adjustment or text generation failed.", {"error": str(exc), "preview_id": preview_id})
        return render_bin_location_helper(errors=[str(exc)], preview_id=preview_id), 400
    record_run(
        "Bin Location Helper",
        "Success",
        f"Built bin-location text for {len(send_result['ready_rows'])} rows.",
        {"adjustment_count": send_result["adjustment_count"], "missing_rows": len(send_result["missing_rows"])},
        [{"label": "Bin Location Text", "url": url_for("download_bin_location_text", filename=output_filename)}],
    )

    return render_bin_location_helper(
        send_result=send_result,
        rows=send_result["rows"],
        processed_rows=send_result["ready_rows"],
        missing_rows=send_result["missing_rows"],
        row_count=len(send_result["rows"]),
        diagnostics=send_result["diagnostics"],
        output_download_url=url_for("download_bin_location_text", filename=output_filename),
        preview_id=preview_id,
    )


@app.get("/bin-location-helper/download/<filename>")
def download_bin_location_text(filename: str):
    file_path = bin_location_file_path(filename)
    if not file_path.exists():
        abort(404)
    return send_file(file_path, as_attachment=True, download_name=filename, mimetype="text/plain")


@app.post("/products-sold/generate")
def products_sold_generate():
    sheet_file = request.files.get("sheet_file")
    sample_output_file = request.files.get("sample_output_file")
    stocktake_file = request.files.get("stocktake_file")
    product_export_path = products_sold_product_export_path()

    errors = []
    if not sheet_file or not sheet_file.filename:
        errors.append("Upload the Cin7 Sales Report Excel file.")
    if not product_export_path.exists():
        errors.append("Upload the saved Products Sold Product Export in Settings.")
    if not stocktake_file or not stocktake_file.filename:
        errors.append("Upload the Cin7 Stock File.")

    if errors:
        if _is_background_request():
            return jsonify({"error": errors[0], "errors": errors}), 400
        return render_products_sold(errors=errors, form=request.form), 400

    if _is_background_request():
        try:
            job_id = uuid.uuid4().hex[:10]
            sheet_upload_path = GENERATED_DIR / f"products-sold-{job_id}-sales{Path(sheet_file.filename).suffix.lower() or '.xlsx'}"
            stocktake_upload_path = GENERATED_DIR / f"products-sold-{job_id}-stock{Path(stocktake_file.filename).suffix.lower() or '.csv'}"
            sample_upload_path = None

            sheet_file.save(sheet_upload_path)
            stocktake_file.save(stocktake_upload_path)
            if sample_output_file and sample_output_file.filename:
                sample_upload_path = GENERATED_DIR / f"products-sold-{job_id}-sample{Path(sample_output_file.filename).suffix.lower() or '.xlsx'}"
                sample_output_file.save(sample_upload_path)

            background_job_id = start_products_sold_job(
                app,
                {
                    "sheet_file_path": str(sheet_upload_path),
                    "stocktake_file_path": str(stocktake_upload_path),
                    "product_export_path": str(product_export_path),
                    "sample_output_path": str(sample_upload_path) if sample_upload_path else None,
                },
            )
        except Exception as exc:  # noqa: BLE001
            return jsonify({"error": str(exc), "errors": [str(exc)]}), 400
        return jsonify(
            {
                "job_id": background_job_id,
                "status_url": url_for("products_sold_generate_status", job_id=background_job_id),
            }
        )

    try:
        with product_export_path.open("rb") as sheet2_file:
            setattr(sheet2_file, "filename", product_export_path.name)
            report_rows, diagnostics = generate_report_with_diagnostics(sheet_file, sheet2_file, stocktake_file)
    except Exception as exc:  # noqa: BLE001
        record_run("Products Sold", "Failed", "Report generation failed.", {"error": str(exc)})
        return render_products_sold(errors=[str(exc)], form=request.form), 400
    workbook = build_workbook(report_rows)
    file_bytes = workbook_to_bytes(workbook)

    output_name = f"products-sold-report-{uuid.uuid4().hex[:8]}.xlsx"
    output_path = GENERATED_DIR / output_name
    output_path.write_bytes(file_bytes)
    record_run(
        "Products Sold",
        "Success",
        f"Generated report with {len(report_rows)} rows.",
        diagnostics,
        [{"label": "Products Sold Report", "url": url_for("download_products_sold", filename=output_name)}],
    )

    comparison = None
    if sample_output_file and sample_output_file.filename:
        comparison = compare_with_sample(sample_output_file, report_rows)

    return render_products_sold(
        diagnostics=diagnostics,
        report_rows=report_rows[:50],
        report_count=len(report_rows),
        download_url=url_for("download_products_sold", filename=output_name),
        comparison=comparison,
    )


@app.get("/products-sold/generate/status/<job_id>")
def products_sold_generate_status(job_id: str):
    try:
        status = products_sold_job_status(job_id)
    except Exception as exc:  # noqa: BLE001
        return jsonify({"error": str(exc)}), 404
    payload = dict(status)
    if status.get("status") == "completed":
        payload["result_url"] = url_for("products_sold_generate_result", job_id=job_id)
    return jsonify(payload)


@app.get("/products-sold/generate/result/<job_id>")
def products_sold_generate_result(job_id: str):
    try:
        result = load_products_sold_result(job_id)
    except Exception as exc:  # noqa: BLE001
        return render_products_sold(errors=[str(exc)]), 404
    comparison = result.get("comparison")
    return render_products_sold(
        diagnostics=result.get("diagnostics"),
        report_rows=result.get("report_rows", []),
        report_count=result.get("report_count", 0),
        download_url=url_for("download_products_sold", filename=result["download_filename"]),
        comparison=comparison,
    )


@app.get("/products-sold/download/<filename>")
def download_products_sold(filename: str):
    file_path = GENERATED_DIR / filename
    if not file_path.exists():
        abort(404)
    return send_file(
        file_path,
        as_attachment=True,
        download_name="Products Sold Report.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@app.get("/cin7-adjustments")
def cin7_adjustments():
    return render_adjustments()


@app.post("/cin7-adjustments/preview")
def cin7_adjustments_preview():
    try:
        preview_id, preview_rows, diagnostics = build_preview()
    except Exception as exc:  # noqa: BLE001
        record_run("Cin7 DVD Adjustments", "Failed", "Preview failed.", {"error": str(exc)})
        return render_adjustments(errors=[str(exc)], form=request.form), 400

    return render_adjustments(
        preview_id=preview_id,
        preview_rows=preview_rows[:100],
        preview_count=len(preview_rows),
        diagnostics=diagnostics,
        form=request.form,
    )


@app.post("/cin7-adjustments/send")
def cin7_adjustments_send():
    preview_id = request.form.get("preview_id", "").strip()

    errors = []
    if not preview_id:
        errors.append("Load the Google Sheet preview before sending.")

    if errors:
        return render_adjustments(errors=errors, form=request.form), 400

    try:
        send_result, log_filename = send_preview_to_cin7(preview_id)
    except Exception as exc:  # noqa: BLE001
        record_run("Cin7 DVD Adjustments", "Failed", "Cin7 send failed.", {"error": str(exc), "preview_id": preview_id})
        return render_adjustments(errors=[str(exc)], form=request.form, preview_id=preview_id), 400
    record_run(
        "Cin7 DVD Adjustments",
        "Success" if send_result["failure_count"] == 0 else "Warning",
        f"Sent {send_result['success_count']} rows, {send_result['failure_count']} failed.",
        {"branch": send_result["branch_label"], "reason": send_result["adjustment_reason"]},
        [{"label": "Adjustment Log", "url": url_for("download_adjustment_log", filename=log_filename)}],
    )

    return render_adjustments(
        send_result=send_result,
        log_download_url=url_for("download_adjustment_log", filename=log_filename),
        preview_rows=send_result["preview_rows"][:100],
        preview_count=len(send_result["preview_rows"]),
        diagnostics=send_result["preview_diagnostics"],
        preview_id=preview_id,
    )


@app.get("/cin7-adjustments/logs/<filename>")
def download_adjustment_log(filename: str):
    file_path = log_file_path(filename)
    if not file_path.exists():
        abort(404)
    return send_file(file_path, as_attachment=True, download_name=filename, mimetype="text/csv")


@app.get("/warehouse-soh")
def warehouse_soh():
    return render_warehouse()


@app.post("/warehouse-soh/generate")
def warehouse_soh_generate():
    calvista_file = request.files.get("calvista_file")
    lonbrook_file = request.files.get("lonbrook_file")
    windsor_file = request.files.get("windsor_file")
    master_file = request.files.get("master_file")

    errors = []
    if not calvista_file or not calvista_file.filename:
        errors.append("Upload the Calvista CSV file.")
    if errors:
        return jsonify({"errors": errors}), 400

    job_id = start_generation_job(calvista_file, lonbrook_file, windsor_file, master_file)
    return jsonify({"job_id": job_id, "status_url": url_for("warehouse_soh_job_status", job_id=job_id), "result_url": url_for("warehouse_soh_result", job_id=job_id)})


@app.get("/warehouse-soh/status/<job_id>")
def warehouse_soh_job_status(job_id: str):
    try:
        status = warehouse_job_status(job_id)
    except Exception as exc:  # noqa: BLE001
        return jsonify({"error": str(exc)}), 404
    if status["status"] == "completed":
        status["result_url"] = url_for("warehouse_soh_result", job_id=job_id)
    return jsonify(status)


@app.get("/warehouse-soh/result/<job_id>")
def warehouse_soh_result(job_id: str):
    try:
        result = load_generation_result(job_id)
    except Exception as exc:  # noqa: BLE001
        return render_warehouse(errors=[str(exc)]), 404

    diagnostics = result["diagnostics"]
    filename = result["filename"]
    record_run(
        "Warehouse SOH Update",
        "Success",
        f"Generated warehouse SOH workbook with {diagnostics['master_rows']} master rows.",
        {"source_counts": diagnostics["source_counts"], "source_origins": diagnostics["source_origins"]},
        [{"label": "Warehouse SOH Workbook", "url": url_for("download_warehouse_workbook", filename=filename)}],
    )
    return render_warehouse(
        diagnostics=diagnostics,
        warehouse_download_url=url_for("download_warehouse_workbook", filename=filename),
    )


@app.post("/warehouse-soh/send")
def warehouse_soh_send():
    job_id = request.form.get("job_id", "").strip()
    current_stock_file_path = request.form.get("current_stock_file_path", "").strip()
    if not job_id:
        return render_warehouse(errors=["Generate the warehouse workbook before sending to Cin7."]), 400
    if not current_stock_file_path:
        return render_warehouse(errors=["Review the Cin7 adjustment summary first and upload the current Cin7 Stock File before sending."]), 400
    if _is_background_request():
        try:
            send_job_id = start_send_job(job_id, current_stock_file_path)
        except Exception as exc:  # noqa: BLE001
            return jsonify({"error": str(exc), "errors": [str(exc)]}), 400
        return jsonify({"job_id": send_job_id, "status_url": url_for("warehouse_soh_send_status", job_id=send_job_id)})
    try:
        send_result, log_name = send_warehouse_adjustments(job_id, current_stock_file_path)
    except Exception as exc:  # noqa: BLE001
        record_run("Warehouse SOH Update", "Failed", "Cin7 warehouse push failed.", {"error": str(exc), "job_id": job_id})
        return render_warehouse(errors=[str(exc)]), 400
    downloads = [{"label": "Adjustment Log", "url": url_for("download_warehouse_log", filename=log_name)}]
    for chunk in send_result["bin_text_chunks"]:
        downloads.append(
            {
                "label": f"Bin Text Part {chunk['part']}",
                "url": url_for("download_warehouse_bin_text", filename=chunk["filename"]),
            }
        )
    record_run(
        "Warehouse SOH Update",
        "Success",
        "Processed warehouse branch target stock updates.",
        {"branch_results": send_result["branch_results"], "bin_location_row_count": send_result["bin_location_row_count"]},
        downloads,
    )
    return render_warehouse(
        send_result=send_result,
        log_download_url=url_for("download_warehouse_log", filename=log_name),
        diagnostics={"job_id": job_id},
    )


@app.post("/warehouse-soh/preview-send")
def warehouse_soh_preview_send():
    job_id = request.form.get("job_id", "").strip()
    current_stock_file = request.files.get("current_stock_file")
    if not job_id:
        return render_warehouse(errors=["Generate the warehouse workbook before reviewing the Cin7 adjustment summary."]), 400
    if not current_stock_file or not current_stock_file.filename:
        return render_warehouse(errors=["Upload the current Cin7 Stock File before reviewing the Warehouse adjustment summary."]), 400
    try:
        current_stock_path = save_current_stock_file(current_stock_file, job_id)
        preview = build_warehouse_adjustment_preview(job_id, str(current_stock_path))
    except Exception as exc:  # noqa: BLE001
        return render_warehouse(errors=[str(exc)]), 400
    generation_result = None
    try:
        generation_result = load_generation_result(job_id)
    except Exception:
        generation_result = None
    return render_warehouse(
        diagnostics=(generation_result or {}).get("diagnostics") or {"job_id": job_id},
        warehouse_download_url=(url_for("download_warehouse_workbook", filename=generation_result["filename"]) if generation_result else None),
        adjustment_preview=preview,
    )


@app.get("/warehouse-soh/send/status/<job_id>")
def warehouse_soh_send_status(job_id: str):
    try:
        status = warehouse_send_job_status(job_id)
    except Exception as exc:  # noqa: BLE001
        return jsonify({"error": str(exc)}), 404
    payload = dict(status)
    if status.get("status") == "completed":
        payload["result_url"] = url_for("warehouse_soh_send_result", job_id=job_id)
    return jsonify(payload)


@app.get("/warehouse-soh/send/result/<job_id>")
def warehouse_soh_send_result(job_id: str):
    try:
        result = load_warehouse_send_result(job_id)
    except Exception as exc:  # noqa: BLE001
        return render_warehouse(errors=[str(exc)]), 404
    send_result = result["send_result"]
    log_name = result["log_name"]
    generation_job_id = result["generation_job_id"]
    downloads = [{"label": "Adjustment Log", "url": url_for("download_warehouse_log", filename=log_name)}]
    for chunk in send_result.get("bin_text_chunks", []):
        downloads.append({"label": f"Bin Location Text Part {chunk['part']}", "url": url_for("download_warehouse_bin_text", filename=chunk["filename"])})
    record_run("Warehouse SOH Update", "Success", "Processed warehouse branch target stock updates.", {"branches": len(send_result["branch_results"])}, downloads)
    return render_warehouse(
        send_result=send_result,
        log_download_url=url_for("download_warehouse_log", filename=log_name),
        diagnostics={"job_id": generation_job_id},
    )


@app.get("/warehouse-soh/download/<filename>")
def download_warehouse_workbook(filename: str):
    file_path = generated_file_path(filename)
    if not file_path.exists():
        abort(404)
    return send_file(
        file_path,
        as_attachment=True,
        download_name=filename,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@app.get("/warehouse-soh/logs/<filename>")
def download_warehouse_log(filename: str):
    file_path = generated_file_path(filename)
    if not file_path.exists():
        abort(404)
    return send_file(file_path, as_attachment=True, download_name=filename, mimetype="text/csv")


@app.get("/warehouse-soh/bin-location-text/<filename>")
def download_warehouse_bin_text(filename: str):
    file_path = generated_file_path(filename)
    if not file_path.exists():
        abort(404)
    return send_file(file_path, as_attachment=True, download_name=filename, mimetype="text/plain")


if __name__ == "__main__":
    port = int(os.environ.get("PORT", "8000"))
    app.run(host="0.0.0.0", port=port, debug=True)
