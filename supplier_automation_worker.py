from __future__ import annotations

import argparse
import json
import os
import sys
import time
from pathlib import Path

try:
    from playwright.sync_api import TimeoutError as PlaywrightTimeoutError
    from playwright.sync_api import sync_playwright
except Exception:  # noqa: BLE001
    sync_playwright = None
    PlaywrightTimeoutError = Exception


BASE_DIR = Path(__file__).resolve().parent
SESSIONS_DIR = BASE_DIR / "data" / "playwright_sessions"
CONTROL_DIR = BASE_DIR / "data" / "playwright_control"
SESSIONS_DIR.mkdir(exist_ok=True)
CONTROL_DIR.mkdir(exist_ok=True)


def main() -> int:
    parser = argparse.ArgumentParser()
    subparsers = parser.add_subparsers(dest="mode", required=True)

    group_parser = subparsers.add_parser("group-action")
    group_parser.add_argument("action")
    group_parser.add_argument("group_id", type=int)

    config_parser = subparsers.add_parser("config-action")
    config_parser.add_argument("action")
    config_parser.add_argument("config_id", type=int)

    session_parser = subparsers.add_parser("session-server")
    session_parser.add_argument("supplier_id", type=int)
    session_parser.add_argument("group_id", type=int)
    session_parser.add_argument("action")

    args = parser.parse_args()

    if sync_playwright is None:
        print("Playwright is not installed. Run: pip install -r requirements.txt && playwright install chromium")
        return 1

    from app import app
    from supplier_automation_logic import _split_delivery_address
    from supplier_orders_models import SupplierAutomationConfig, SupplierOrderGroup

    with app.app_context():
        if args.mode == "group-action":
            group = SupplierOrderGroup.query.get(args.group_id)
            if not group:
                print(f"Supplier order group {args.group_id} was not found.")
                return 1
            config = SupplierAutomationConfig.query.filter_by(supplier_id=group.supplier_id).first()
            if not config:
                print("Supplier automation config is missing.")
                return 1
            payload = {
                "supplier_name": group.supplier.name if group.supplier else "supplier",
                "customer_name": group.sales_order.customer_name if group.sales_order else "",
                "customer_email": _extract_order_contact(group.sales_order, "customer_email", ("email", "customerEmail", "deliveryEmail", "billingEmail")),
                "customer_phone": _extract_order_contact(group.sales_order, "customer_phone", ("mobile", "phone", "telephone", "customerPhone", "deliveryPhone")),
                "address": _split_delivery_address(group.sales_order.delivery_address if group.sales_order else ""),
                "lines": [
                    {
                        "supplier_sku": line.supplier_sku or "",
                        "barcode": line.barcode or "",
                        "quantity": line.quantity,
                        "product_url": line.product_url or "",
                        "product_name": line.product_name or "",
                    }
                    for line in group.lines
                ],
            }
            return run_group_action(args.action, config, payload)

        if args.mode == "session-server":
            config = SupplierAutomationConfig.query.filter_by(supplier_id=args.supplier_id).first()
            if not config:
                print("Supplier automation config is missing.")
                return 1
            return run_session_server(args.supplier_id, args.group_id, args.action, config)

        config = SupplierAutomationConfig.query.get(args.config_id)
        if not config:
            print(f"Supplier automation config {args.config_id} was not found.")
            return 1
        return run_config_action(args.action, config)


def run_config_action(action: str, config) -> int:
    with sync_playwright() as p:
        context = _launch_context(p, config.supplier.name if config.supplier else "supplier")
        page = context.new_page()
        try:
            if action == "open-login":
                if not config.login_url:
                    print("login_url is missing.")
                    return 1
                page.goto(config.login_url)
                _hold_browser(page, "Login page opened. You can log in manually now.")
            elif action == "test-search":
                target_url = config.search_url or config.login_url
                if not target_url:
                    print("search_url or login_url is missing.")
                    return 1
                page.goto(target_url)
                if config.search_box_selector:
                    page.wait_for_selector(config.search_box_selector, timeout=8000)
                    page.fill(config.search_box_selector, "test")
                _hold_browser(page, "Search selector test opened. Review the filled field before closing.")
            elif action == "test-add-to-cart":
                target_url = config.search_url or config.login_url
                if not target_url:
                    print("search_url or login_url is missing.")
                    return 1
                page.goto(target_url)
                if config.add_to_cart_selector:
                    page.wait_for_selector(config.add_to_cart_selector, timeout=8000)
                _hold_browser(page, "Add-to-cart selector test opened. Review the page before closing.")
            else:
                print(f"Unknown config action: {action}")
                return 1
            return 0
        finally:
            context.close()


def run_group_action(action: str, config, payload: dict) -> int:
    with sync_playwright() as p:
        context = _launch_context(p, payload["supplier_name"])
        page = context.new_page()
        try:
            if action == "open-login":
                if not config.login_url:
                    print("login_url is missing.")
                    return 1
                page.goto(config.login_url)
                _hold_browser(page, "Supplier login page opened. Log in manually, then close the browser when ready.")
                return 0

            if action == "open-cart":
                if not config.cart_url:
                    print("cart_url is missing.")
                    return 1
                page.goto(config.cart_url)
                _hold_browser(page, "Cart opened. Review the cart before closing.")
                return 0

            if action == "fill-customer":
                if not config.cart_url:
                    print("cart_url is missing.")
                    return 1
                page.goto(config.cart_url)
                _fill_customer_details(page, config, payload)
                _hold_browser(page, "Customer details were filled where selectors were available. Review before closing.")
                return 0

            if action == "prepare-cart":
                _prepare_cart(page, config, payload)
                if config.cart_url:
                    page.goto(config.cart_url)
                _hold_browser(page, "Cart preparation is complete. Review the cart manually. Do not place the order from this automation.")
                return 0

            print(f"Unknown group action: {action}")
            return 1
        finally:
            context.close()


def run_session_server(supplier_id: int, initial_group_id: int, initial_action: str, config) -> int:
    status_path = _status_path(supplier_id)
    queue_path = _queue_path(supplier_id)
    _write_status(
        status_path,
        {
            "active": True,
            "pid": os.getpid(),
            "supplier_id": supplier_id,
            "current_action": initial_action,
            "current_group_id": initial_group_id,
            "message": "Starting browser session.",
        },
    )

    with sync_playwright() as p:
        context = _launch_context(p, config.supplier.name if config.supplier else "supplier")
        page = context.new_page()
        try:
            _process_group_command(page, config, initial_group_id, initial_action, status_path)
            _write_status(
                status_path,
                {
                    "active": True,
                    "pid": os.getpid(),
                    "supplier_id": supplier_id,
                    "current_action": "idle",
                    "current_group_id": initial_group_id,
                    "message": "Session is open. Queue the next action from the app or close the browser when done.",
                },
            )
            while True:
                if page.is_closed():
                    break
                command = _pop_next_command(queue_path)
                if command:
                    next_group_id = int(command.get("group_id") or 0)
                    next_action = command.get("action") or ""
                    if next_group_id and next_action:
                        _process_group_command(page, config, next_group_id, next_action, status_path)
                        _write_status(
                            status_path,
                            {
                                "active": True,
                                "pid": os.getpid(),
                                "supplier_id": supplier_id,
                                "current_action": "idle",
                                "current_group_id": next_group_id,
                                "message": f"Finished {next_action}. Session is waiting for the next action.",
                            },
                        )
                page.wait_for_timeout(1000)
        finally:
            _write_status(
                status_path,
                {
                    "active": False,
                    "pid": os.getpid(),
                    "supplier_id": supplier_id,
                    "current_action": "closed",
                    "current_group_id": initial_group_id,
                    "message": "Browser session closed.",
                },
            )
            context.close()
    return 0


def _prepare_cart(page, config, payload: dict) -> None:
    for index, line in enumerate(payload["lines"], start=1):
        print(f"Preparing line {index}: {json.dumps(line)}")
        if line["product_url"]:
            page.goto(line["product_url"])
        else:
            if not config.search_url or not config.search_box_selector:
                print(f"Line {index}: search_url or search_box_selector is missing; manual action required.")
                continue
            page.goto(config.search_url)
            query = line["supplier_sku"] or line["barcode"]
            if not query:
                print(f"Line {index}: no product_url, supplier_sku, or barcode available; manual action required.")
                continue
            try:
                page.wait_for_selector(config.search_box_selector, timeout=10000)
                page.fill(config.search_box_selector, query)
            except PlaywrightTimeoutError:
                print(
                    f"Line {index}: search box selector not found for query {query}; "
                    "review the supplier config or search manually."
                )
                continue
            except Exception as exc:  # noqa: BLE001
                print(
                    f"Line {index}: search box selector failed for query {query}; "
                    f"review the supplier config or search manually. Error: {exc}"
                )
                continue
            if config.search_submit_selector:
                try:
                    page.click(config.search_submit_selector)
                except PlaywrightTimeoutError:
                    print(
                        f"Line {index}: search submit selector not found for query {query}; "
                        "press search manually."
                    )
                    continue
                except Exception as exc:  # noqa: BLE001
                    print(
                        f"Line {index}: search submit selector failed for query {query}; "
                        f"press search manually. Error: {exc}"
                    )
                    continue
            else:
                page.keyboard.press("Enter")
            if config.product_result_selector:
                try:
                    page.wait_for_selector(config.product_result_selector, timeout=8000)
                    page.locator(config.product_result_selector).first.click()
                except PlaywrightTimeoutError:
                    print(f"Line {index}: product result selector not found for query {query}; manual action required.")
                    continue
                except Exception as exc:  # noqa: BLE001
                    print(
                        f"Line {index}: product result selector failed for query {query}; "
                        f"manual action required. Error: {exc}"
                    )
                    continue

        if config.quantity_input_selector:
            try:
                page.wait_for_selector(config.quantity_input_selector, timeout=8000)
                page.fill(config.quantity_input_selector, str(max(int(line["quantity"] or 0), 1)))
            except PlaywrightTimeoutError:
                print(f"Line {index}: quantity input selector not found; manual quantity update required.")
            except Exception as exc:  # noqa: BLE001
                print(f"Line {index}: quantity input selector failed; manual quantity update required. Error: {exc}")
        else:
            print(f"Line {index}: quantity_input_selector missing; manual quantity update required.")

        if config.add_to_cart_selector:
            try:
                page.wait_for_selector(config.add_to_cart_selector, timeout=8000)
                page.click(config.add_to_cart_selector)
                page.wait_for_timeout(1500)
            except PlaywrightTimeoutError:
                print(f"Line {index}: add_to_cart_selector not found; manual add-to-cart required.")
            except Exception as exc:  # noqa: BLE001
                print(f"Line {index}: add_to_cart_selector failed; manual add-to-cart required. Error: {exc}")
        else:
            print(f"Line {index}: add_to_cart_selector missing; manual add-to-cart required.")


def _fill_customer_details(page, config, payload: dict) -> None:
    address = payload["address"]
    _advance_checkout_if_configured(page, config)
    first_name, last_name = _split_name(payload["customer_name"])
    combined_street = " ".join(part for part in [address["line1"], address["line2"]] if part).strip()
    _fill_if_present(page, config.customer_name_selector, payload["customer_name"])
    _fill_if_present(page, config.shipping_firstname_selector, first_name)
    _fill_if_present(page, config.shipping_lastname_selector, last_name)
    if config.address_line1_selector and not config.address_line2_selector:
        _fill_if_present(page, config.address_line1_selector, combined_street or address["line1"])
    else:
        _fill_if_present(page, config.address_line1_selector, address["line1"])
        _fill_if_present(page, config.address_line2_selector, address["line2"])
    _fill_if_present(page, config.suburb_city_selector, address["city"])
    _fill_if_present(page, config.state_selector, address["state"])
    _fill_if_present(page, config.postcode_selector, address["postcode"])
    _fill_if_present(page, config.phone_selector, payload.get("customer_phone", ""))
    _fill_if_present(page, config.email_selector, payload.get("customer_email", ""))


def _advance_checkout_if_configured(page, config) -> None:
    _click_if_present(
        page,
        config.proceed_to_checkout_selector,
        "Proceed to checkout selector not found; review the cart manually.",
        wait_after_ms=1500,
    )
    _check_if_present(
        page,
        config.ship_to_different_address_selector,
        "Ship to different address selector not found; choose it manually if needed.",
        wait_after_ms=500,
    )
    _click_if_present(
        page,
        config.billing_continue_selector,
        "Billing continue selector not found; advance the checkout manually if needed.",
        wait_after_ms=1500,
    )
    _select_if_present(
        page,
        config.shipping_address_select_selector,
        "",
        "Shipping address selector not found or new address option unavailable; select New Address manually if needed.",
        wait_after_ms=1000,
    )


def _fill_if_present(page, selector: str | None, value: str) -> None:
    if not selector:
        return
    try:
        page.wait_for_selector(selector, timeout=6000)
        locator = page.locator(selector).first
        tag_name = (locator.evaluate("(element) => element.tagName") or "").lower()
        if tag_name == "select":
            _select_best_option(locator, value or "")
        else:
            locator.fill(value or "")
    except PlaywrightTimeoutError:
        print(f"Selector not found while filling field: {selector}")
    except Exception as exc:  # noqa: BLE001
        print(f"Could not fill field {selector}: {exc}")


def _select_best_option(locator, value: str) -> None:
    desired = (value or "").strip()
    if not desired:
        locator.select_option(value="")
        return

    options = locator.locator("option")
    count = options.count()
    normalized_target = _normalize_option_text(desired)
    matching_value = None
    for index in range(count):
        option = options.nth(index)
        text = _normalize_option_text(option.inner_text())
        option_value = option.get_attribute("value") or ""
        if text == normalized_target:
            matching_value = option_value
            break
    if matching_value is None:
        for index in range(count):
            option = options.nth(index)
            text = _normalize_option_text(option.inner_text())
            option_value = option.get_attribute("value") or ""
            if normalized_target and normalized_target in text:
                matching_value = option_value
                break
    if matching_value is None:
        raise ValueError(f"No select option matched {desired!r}")
    locator.select_option(value=matching_value)


def _normalize_option_text(value: str) -> str:
    return " ".join((value or "").strip().lower().split())


def _click_if_present(page, selector: str | None, warning: str, wait_after_ms: int = 0) -> None:
    if not selector:
        return
    try:
        page.wait_for_selector(selector, timeout=6000)
        page.click(selector)
        if wait_after_ms:
            page.wait_for_timeout(wait_after_ms)
    except PlaywrightTimeoutError:
        print(warning)


def _check_if_present(page, selector: str | None, warning: str, wait_after_ms: int = 0) -> None:
    if not selector:
        return
    try:
        page.wait_for_selector(selector, timeout=6000)
        page.check(selector)
        if wait_after_ms:
            page.wait_for_timeout(wait_after_ms)
    except PlaywrightTimeoutError:
        print(warning)


def _select_if_present(page, selector: str | None, value: str, warning: str, wait_after_ms: int = 0) -> None:
    if not selector:
        return
    try:
        page.wait_for_selector(selector, timeout=6000)
        page.select_option(selector, value=value)
        if wait_after_ms:
            page.wait_for_timeout(wait_after_ms)
    except (PlaywrightTimeoutError, Exception):  # noqa: BLE001
        print(warning)


def _split_name(full_name: str) -> tuple[str, str]:
    parts = [part for part in (full_name or "").strip().split() if part]
    if not parts:
        return "", ""
    if len(parts) == 1:
        return parts[0], ""
    return parts[0], " ".join(parts[1:])


def _launch_context(playwright, supplier_name: str):
    supplier_slug = supplier_name.lower().replace(" ", "-").replace("/", "-")
    user_data_dir = SESSIONS_DIR / supplier_slug
    return playwright.chromium.launch_persistent_context(
        str(user_data_dir),
        headless=False,
    )


def _load_group_payload(group_id: int) -> tuple[dict, object]:
    from app import app
    from supplier_automation_logic import _extract_order_contact, _split_delivery_address
    from supplier_orders_models import SupplierAutomationConfig, SupplierOrderGroup

    with app.app_context():
        group = SupplierOrderGroup.query.get(group_id)
        if not group:
            raise ValueError(f"Supplier order group {group_id} was not found.")
        config = SupplierAutomationConfig.query.filter_by(supplier_id=group.supplier_id).first()
        if not config:
            raise ValueError("Supplier automation config is missing.")
        payload = {
            "supplier_name": group.supplier.name if group.supplier else "supplier",
            "customer_name": group.sales_order.customer_name if group.sales_order else "",
            "customer_email": _extract_order_contact(group.sales_order, "customer_email", ("email", "customerEmail", "deliveryEmail", "billingEmail")),
            "customer_phone": _extract_order_contact(group.sales_order, "customer_phone", ("mobile", "phone", "telephone", "customerPhone", "deliveryPhone")),
            "address": _split_delivery_address(group.sales_order.delivery_address if group.sales_order else ""),
            "lines": [
                {
                    "supplier_sku": line.supplier_sku or "",
                    "barcode": line.barcode or "",
                    "quantity": line.quantity,
                    "product_url": line.product_url or "",
                    "product_name": line.product_name or "",
                }
                for line in group.lines
            ],
        }
        return payload, config


def _process_group_command(page, config, group_id: int, action: str, status_path: Path) -> None:
    payload, fresh_config = _load_group_payload(group_id)
    config = fresh_config
    _write_status(
        status_path,
        {
            "active": True,
            "pid": os.getpid(),
            "supplier_id": config.supplier_id,
            "current_action": action,
            "current_group_id": group_id,
            "message": f"Running {action} for group {group_id}.",
        },
    )
    print(f"Processing queued action: group={group_id} action={action}")
    if action == "open-login":
        if not config.login_url:
            print("login_url is missing.")
            return
        page.goto(config.login_url)
        return
    if action == "open-cart":
        if not config.cart_url:
            print("cart_url is missing.")
            return
        page.goto(config.cart_url)
        return
    if action == "fill-customer":
        if not config.cart_url:
            print("cart_url is missing.")
            return
        page.goto(config.cart_url)
        _fill_customer_details(page, config, payload)
        return
    if action == "prepare-cart":
        _prepare_cart(page, config, payload)
        if config.cart_url:
            page.goto(config.cart_url)
        return
    print(f"Unknown queued action: {action}")


def _status_path(supplier_id: int) -> Path:
    return CONTROL_DIR / f"supplier-{supplier_id}-status.json"


def _queue_path(supplier_id: int) -> Path:
    return CONTROL_DIR / f"supplier-{supplier_id}-queue.jsonl"


def _write_status(path: Path, values: dict) -> None:
    payload = dict(values)
    payload["last_updated"] = time.strftime("%Y-%m-%dT%H:%M:%S")
    path.write_text(json.dumps(payload, indent=2, sort_keys=True), encoding="utf-8")


def _pop_next_command(path: Path) -> dict | None:
    if not path.exists():
        return None
    lines = [line for line in path.read_text(encoding="utf-8").splitlines() if line.strip()]
    if not lines:
        return None
    first = json.loads(lines[0])
    remainder = lines[1:]
    path.write_text("\n".join(remainder) + ("\n" if remainder else ""), encoding="utf-8")
    return first


def _hold_browser(page, message: str) -> None:
    print(message)
    print("The browser will stay open for up to 15 minutes or until you close it.")
    page.wait_for_timeout(15 * 60 * 1000)


if __name__ == "__main__":
    raise SystemExit(main())
