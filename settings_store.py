from __future__ import annotations

import json
from copy import deepcopy
from pathlib import Path


BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "data"
DATA_DIR.mkdir(exist_ok=True)
SETTINGS_PATH = DATA_DIR / "settings.json"


DEFAULT_SETTINGS = {
    "cin7": {
        "api_username": "",
        "connection_key": "",
    },
    "products_sold": {
        "product_export_filename": "ProductExport-4-05-2026.csv",
        "excluded_codes": [
            "1-NOATTRIBUTES-SHOP-NONE-60631",
            "RHINO RIZEN 10PACK-NOATTRIBUTES-SHOP-NONE-68865",
            "JJ Black-NOATTRIBUTES-SHOP-NONE-13649",
            "JJGoldTriple-NOATTRIBUTES-SHOP-NONE-54427",
            "JJPlat-NOATTRIBUTES-SHOP-NONE-6300",
            "PHA-PPCAT",
            "SK-NOATTRIBUTES-SHOP-NONE-60633",
            "SUPER KAMAGRA-NOATTRIBUTES-SHOP-NONE-60652",
            "Amsterdam-NOATTRIBUTES-SHOP-NONE-12047",
            "KAMAGRA GOLD-NOATTRIBUTES-SHOP-NONE-60651",
            "KAMAGRA JELLY 1PK-NOATTRIBUTES-SHOP-NONE-68861",
            "KAMAGRA JELLY 2 Pack-NOATTRIBUTES-SHOP-NONE-68962",
            "KAMAGRA JELLY-NOATTRIBUTES-SHOP-NONE-60653",
            "LOVEGRA PILL-NOATTRIBUTES-SHOP-NONE-68853",
            "RUSH30-NOATTRIBUTES-SHOP-NONE-53182",
            "SK 10PACK-NOATTRIBUTES-SHOP-NONE-68866",
            "SuperBlack30-NOATTRIBUTES-SHOP-NONE-53844",
            "SuperKamagraJelly SINGLE-NOATTRIBUTES-SHOP-NONE-63",
        ]
    },
    "cin7_adjustments": {
        "google_sheet_url": "",
        "google_sheet_gid": "0",
        "default_branch_name": "Adultsmart Kogarah",
        "default_adjustment_reason": "Dvd Adjustment Via Web App",
    },
    "warehouse": {
        "template_filename": "WH SOH Update Template.xlsx",
        "master_filename": "ProductExport-4-05-2026.csv",
        "adjustment_reason": "Warehouse SOH Update Via Web App",
        "supplier_urls": {
            "Claredale": "",
            "Fleshlight": "",
            "Love in Leather": "",
        },
        "branch_map": {
            "WH": "Warehouse",
            "SOHCal": "Calvista",
            "SOHCla": "Claredale",
            "SOHLonLIL": "Lon and LIL",
            "SOHWin": "Windsor",
        },
    },
    "pp_code_lookup": {
        "master_filename": "Sample WH Code seeesvee.csv",
    },
    "dropship_orders": {
        "calvista_recipient_email": "",
        "claredale_recipient_email": "",
        "calvista_addressee_name": "Lisa",
        "claredale_addressee_name": "Pat",
        "email_subject": "Lifestyle Centres Pty Ltd ILIFE0 Dropship Order",
        "sender_display_name": "Dispatch Team",
        "cc_emails": "",
    },
    "gmail": {
        "oauth_client_id": "",
        "oauth_client_secret": "",
    },
    "supplier_download": {
        "profiles": {
            "windsor": {
                "label": "Windsor",
                "protocol": "ftp",
                "host": "",
                "port": "21",
                "username": "",
                "password": "",
                "remote_path": "/shopify_fullstockimport.csv",
                "local_filename": "shopify_fullstockimport.csv",
            },
            "lonbrook": {
                "label": "Lonbrook",
                "protocol": "sftp",
                "host": "",
                "port": "22",
                "username": "",
                "password": "",
                "remote_path": "/Lonbrook/Datafeed/lonbrook.csv",
                "local_filename": "lonbrook.csv",
            },
        },
    },
}


def load_settings() -> dict:
    if not SETTINGS_PATH.exists():
        save_settings(DEFAULT_SETTINGS)
        return deepcopy(DEFAULT_SETTINGS)

    settings = json.loads(SETTINGS_PATH.read_text(encoding="utf-8"))
    merged = deepcopy(DEFAULT_SETTINGS)
    _deep_merge(merged, settings)
    return merged


def save_settings(settings: dict) -> None:
    SETTINGS_PATH.write_text(json.dumps(settings, indent=2), encoding="utf-8")


def settings_context() -> dict:
    settings = load_settings()
    supplier_profiles = settings["supplier_download"]["profiles"]
    return {
        "cin7_api_username": settings["cin7"]["api_username"],
        "cin7_connection_key": settings["cin7"]["connection_key"],
        "products_sold_product_export_file_label": settings["products_sold"]["product_export_filename"],
        "products_sold_excluded_codes": "\n".join(settings["products_sold"]["excluded_codes"]),
        "google_sheet_url": settings["cin7_adjustments"]["google_sheet_url"],
        "google_sheet_gid": settings["cin7_adjustments"]["google_sheet_gid"],
        "default_branch_name": settings["cin7_adjustments"]["default_branch_name"],
        "default_adjustment_reason": settings["cin7_adjustments"]["default_adjustment_reason"],
        "warehouse_template_filename": settings["warehouse"]["template_filename"],
        "warehouse_master_filename": settings["warehouse"]["master_filename"],
        "warehouse_adjustment_reason": settings["warehouse"]["adjustment_reason"],
        "warehouse_url_claredale": settings["warehouse"]["supplier_urls"]["Claredale"],
        "warehouse_url_fleshlight": settings["warehouse"]["supplier_urls"]["Fleshlight"],
        "warehouse_url_love_in_leather": settings["warehouse"]["supplier_urls"]["Love in Leather"],
        "warehouse_branch_wh": settings["warehouse"]["branch_map"]["WH"],
        "warehouse_branch_sohcal": settings["warehouse"]["branch_map"]["SOHCal"],
        "warehouse_branch_sohcla": settings["warehouse"]["branch_map"]["SOHCla"],
        "warehouse_branch_sohlonlil": settings["warehouse"]["branch_map"]["SOHLonLIL"],
        "warehouse_branch_sohwin": settings["warehouse"]["branch_map"]["SOHWin"],
        "warehouse_template_file_label": settings["warehouse"]["template_filename"],
        "warehouse_master_file_label": settings["warehouse"]["master_filename"],
        "pp_lookup_master_file_label": settings["pp_code_lookup"]["master_filename"],
        "dropship_calvista_recipient_email": settings["dropship_orders"]["calvista_recipient_email"],
        "dropship_claredale_recipient_email": settings["dropship_orders"]["claredale_recipient_email"],
        "dropship_calvista_addressee_name": settings["dropship_orders"]["calvista_addressee_name"],
        "dropship_claredale_addressee_name": settings["dropship_orders"]["claredale_addressee_name"],
        "dropship_email_subject": settings["dropship_orders"]["email_subject"],
        "dropship_sender_display_name": settings["dropship_orders"]["sender_display_name"],
        "dropship_cc_emails": settings["dropship_orders"]["cc_emails"],
        "supplier_download_profiles": supplier_profiles,
        "supplier_windsor": supplier_profiles["windsor"],
        "supplier_lonbrook": supplier_profiles["lonbrook"],
    }


def update_settings_from_form(form, files=None) -> None:
    settings = load_settings()
    settings["cin7"]["api_username"] = form.get("cin7_api_username", "").strip()
    settings["cin7"]["connection_key"] = form.get("cin7_connection_key", "").strip()
    settings["products_sold"]["excluded_codes"] = [
        line.strip()
        for line in form.get("products_sold_excluded_codes", "").splitlines()
        if line.strip()
    ]
    settings["cin7_adjustments"]["google_sheet_url"] = form.get("google_sheet_url", "").strip()
    settings["cin7_adjustments"]["google_sheet_gid"] = form.get("google_sheet_gid", "").strip() or "0"
    settings["cin7_adjustments"]["default_branch_name"] = form.get("default_branch_name", "").strip()
    settings["cin7_adjustments"]["default_adjustment_reason"] = form.get("default_adjustment_reason", "").strip()
    settings["warehouse"]["adjustment_reason"] = form.get("warehouse_adjustment_reason", "").strip()
    settings["warehouse"]["supplier_urls"]["Claredale"] = form.get("warehouse_url_claredale", "").strip()
    settings["warehouse"]["supplier_urls"]["Fleshlight"] = form.get("warehouse_url_fleshlight", "").strip()
    settings["warehouse"]["supplier_urls"]["Love in Leather"] = form.get("warehouse_url_love_in_leather", "").strip()
    settings["warehouse"]["branch_map"]["WH"] = form.get("warehouse_branch_wh", "").strip()
    settings["warehouse"]["branch_map"]["SOHCal"] = form.get("warehouse_branch_sohcal", "").strip()
    settings["warehouse"]["branch_map"]["SOHCla"] = form.get("warehouse_branch_sohcla", "").strip()
    settings["warehouse"]["branch_map"]["SOHLonLIL"] = form.get("warehouse_branch_sohlonlil", "").strip()
    settings["warehouse"]["branch_map"]["SOHWin"] = form.get("warehouse_branch_sohwin", "").strip()
    settings["dropship_orders"]["calvista_recipient_email"] = form.get("dropship_calvista_recipient_email", "").strip()
    settings["dropship_orders"]["claredale_recipient_email"] = form.get("dropship_claredale_recipient_email", "").strip()
    settings["dropship_orders"]["calvista_addressee_name"] = form.get("dropship_calvista_addressee_name", "").strip() or "Lisa"
    settings["dropship_orders"]["claredale_addressee_name"] = form.get("dropship_claredale_addressee_name", "").strip() or "Pat"
    settings["dropship_orders"]["email_subject"] = form.get("dropship_email_subject", "").strip()
    settings["dropship_orders"]["sender_display_name"] = form.get("dropship_sender_display_name", "").strip() or "Dispatch Team"
    settings["dropship_orders"]["cc_emails"] = form.get("dropship_cc_emails", "").strip()
    _update_supplier_profile_from_form(settings, form, "windsor")
    _update_supplier_profile_from_form(settings, form, "lonbrook")

    if files is not None:
        template_file = files.get("warehouse_template_file")
        master_file = files.get("warehouse_master_file")
        if template_file and getattr(template_file, "filename", ""):
            settings["warehouse"]["template_filename"] = _store_uploaded_data_file(template_file)
        if master_file and getattr(master_file, "filename", ""):
            settings["warehouse"]["master_filename"] = _store_uploaded_data_file(master_file)
        pp_lookup_master_file = files.get("pp_lookup_master_file")
        if pp_lookup_master_file and getattr(pp_lookup_master_file, "filename", ""):
            settings["pp_code_lookup"]["master_filename"] = _store_uploaded_data_file(pp_lookup_master_file)
        products_sold_product_export_file = files.get("products_sold_product_export_file")
        if products_sold_product_export_file and getattr(products_sold_product_export_file, "filename", ""):
            settings["products_sold"]["product_export_filename"] = _store_uploaded_data_file(products_sold_product_export_file)

    save_settings(settings)


def warehouse_template_path(settings: dict | None = None) -> Path:
    active = settings or load_settings()
    return DATA_DIR / active["warehouse"]["template_filename"]


def warehouse_master_path(settings: dict | None = None) -> Path:
    active = settings or load_settings()
    return DATA_DIR / active["warehouse"]["master_filename"]


def pp_lookup_master_path(settings: dict | None = None) -> Path:
    active = settings or load_settings()
    return DATA_DIR / active["pp_code_lookup"]["master_filename"]


def products_sold_product_export_path(settings: dict | None = None) -> Path:
    active = settings or load_settings()
    return DATA_DIR / active["products_sold"]["product_export_filename"]


def _store_uploaded_data_file(file_obj) -> str:
    filename = Path(file_obj.filename).name
    if not filename:
        raise ValueError("Uploaded settings file is missing a filename.")
    data = file_obj.read()
    if hasattr(file_obj, "seek"):
        file_obj.seek(0)
    (DATA_DIR / filename).write_bytes(data)
    return filename


def _update_supplier_profile_from_form(settings: dict, form, profile_key: str) -> None:
    profile = settings["supplier_download"]["profiles"][profile_key]
    prefix = f"supplier_{profile_key}"
    profile["protocol"] = form.get(f"{prefix}_protocol", profile["protocol"]).strip().lower()
    profile["host"] = form.get(f"{prefix}_host", "").strip()
    profile["port"] = form.get(f"{prefix}_port", "").strip()
    profile["username"] = form.get(f"{prefix}_username", "").strip()
    profile["password"] = form.get(f"{prefix}_password", "").strip()
    profile["remote_path"] = form.get(f"{prefix}_remote_path", "").strip()
    profile["local_filename"] = form.get(f"{prefix}_local_filename", "").strip()


def _deep_merge(base: dict, override: dict) -> None:
    for key, value in override.items():
        if isinstance(value, dict) and isinstance(base.get(key), dict):
            _deep_merge(base[key], value)
        else:
            base[key] = value
