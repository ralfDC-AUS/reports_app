from __future__ import annotations

import csv
import io
import re
import sys
from dataclasses import dataclass
from pathlib import Path

from openpyxl import load_workbook

from settings_store import load_settings, pp_lookup_master_path


SKU_ALIASES = (
    "sku",
    "productcode",
    "productsku",
    "code",
    "itemcode",
    "itemsku",
    "model",
)
BARCODE_ALIASES = (
    "barcode",
    "ean",
    "upc",
    "barcode1",
    "productbarcode",
)
PP_CODE_ALIASES = (
    "ppcode",
    "pp",
    "warehousecode",
    "whcode",
    "whscode",
    "location",
    "bin",
    "binlocation",
    "shelf",
    "shelfcode",
)
PRODUCT_ALIASES = (
    "product",
    "productname",
    "name",
    "title",
    "description",
    "itemname",
)


@dataclass(frozen=True)
class LookupRow:
    sku: str
    barcode: str
    product_name: str
    pp_code: str


def pp_lookup_context() -> dict[str, object]:
    active_settings = load_settings()
    master_file = pp_lookup_master_path(active_settings)
    return {
        "master_filename": master_file.name if master_file.exists() else "No master file saved",
    }


def lookup_codes(query_text: str) -> tuple[list[dict[str, object]], dict[str, object]]:
    source_path = _ensure_master_file()
    rows = _read_source_rows(source_path)
    if rows and len(rows) > 1 and len(rows[0]) == 1 and _normalize_header(rows[0][0]) == "productsallfeed":
        rows = rows[1:]
    if not rows:
        raise ValueError("The lookup file is empty.")

    headers = [_clean_text(value) for value in rows[0]]
    sku_index = _find_column_index(headers, SKU_ALIASES, "SKU")
    barcode_index = _find_column_index(headers, BARCODE_ALIASES, "Barcode")
    pp_code_index = _find_column_index(headers, PP_CODE_ALIASES, "PP Code / Warehouse Code")
    product_index = _find_optional_column_index(headers, PRODUCT_ALIASES)

    lookup_rows: list[LookupRow] = []
    for row in rows[1:]:
        sku = _clean_text(_cell(row, sku_index))
        barcode = _clean_text(_cell(row, barcode_index))
        pp_code = _clean_text(_cell(row, pp_code_index))
        product_name = _clean_text(_cell(row, product_index)) if product_index is not None else ""

        if not sku and not barcode:
            continue

        lookup_rows.append(
            LookupRow(
                sku=sku,
                barcode=barcode,
                product_name=product_name,
                pp_code=pp_code,
            )
        )

    query_lines = [line.strip() for line in query_text.splitlines() if line.strip()]
    if not query_lines:
        raise ValueError("Enter at least one SKU or barcode to look up.")

    sku_map: dict[str, list[LookupRow]] = {}
    barcode_map: dict[str, list[LookupRow]] = {}
    for row in lookup_rows:
        normalized_sku = _normalize_sku(row.sku)
        normalized_barcode = _normalize_barcode(row.barcode)
        if normalized_sku:
            sku_map.setdefault(normalized_sku, []).append(row)
        if normalized_barcode:
            barcode_map.setdefault(normalized_barcode, []).append(row)

    results: list[dict[str, object]] = []
    matched_queries = 0
    for query in query_lines:
        normalized_query_sku = _normalize_sku(query)
        normalized_query_barcode = _normalize_barcode(query)

        matches: list[tuple[LookupRow, str]] = []
        for row in sku_map.get(normalized_query_sku, []):
            matches.append((row, "SKU"))
        for row in barcode_map.get(normalized_query_barcode, []):
            matches.append((row, "Barcode"))

        deduped_matches: list[tuple[LookupRow, str]] = []
        seen = set()
        for row, match_type in matches:
            key = (row.sku, row.barcode, row.pp_code, row.product_name)
            if key in seen:
                continue
            seen.add(key)
            deduped_matches.append((row, match_type))

        if deduped_matches:
            matched_queries += 1
            for row, match_type in deduped_matches:
                results.append(
                    {
                        "query": query,
                        "match_type": match_type,
                        "sku": row.sku or "0",
                        "barcode": row.barcode or "0",
                        "product_name": row.product_name or "0",
                        "pp_code": row.pp_code or "0",
                        "status": "Found",
                    }
                )
        else:
            results.append(
                {
                    "query": query,
                    "match_type": "No match",
                    "sku": "0",
                    "barcode": "0",
                    "product_name": "0",
                    "pp_code": "0",
                    "status": "Not found",
                }
            )

    diagnostics = {
        "query_count": len(query_lines),
        "matched_queries": matched_queries,
        "unmatched_queries": len(query_lines) - matched_queries,
        "source_row_count": len(lookup_rows),
        "headers": headers,
        "master_filename": source_path.name,
    }
    return results, diagnostics


def _ensure_master_file() -> Path:
    master_path = pp_lookup_master_path(load_settings())
    if not master_path.exists():
        raise ValueError("The saved PP code master file is missing. Upload it in Settings first.")
    return master_path


def _read_source_rows(source) -> list[list[object]]:
    if isinstance(source, Path):
        filename = source.name.lower()
        if filename.endswith(".csv"):
            csv.field_size_limit(min(sys.maxsize, 10**9))
            content = source.read_text(encoding="utf-8-sig", errors="replace")
            return list(csv.reader(io.StringIO(content)))
        if filename.endswith((".xlsx", ".xlsm", ".xltx", ".xltm")):
            workbook = load_workbook(source, data_only=True)
            sheet = workbook.active
            return [list(row) for row in sheet.iter_rows(values_only=True)]
        raise ValueError("The saved PP code master file must be CSV or Excel.")

    source_file = source
    filename = _clean_text(getattr(source_file, "filename", "")).lower()
    if filename.endswith(".csv"):
        csv.field_size_limit(min(sys.maxsize, 10**9))
        content = source_file.read().decode("utf-8-sig", errors="replace")
        if hasattr(source_file, "seek"):
            source_file.seek(0)
        return list(csv.reader(io.StringIO(content)))

    if filename.endswith((".xlsx", ".xlsm", ".xltx", ".xltm")):
        workbook = load_workbook(source_file, data_only=True)
        sheet = workbook.active
        return [list(row) for row in sheet.iter_rows(values_only=True)]

    raise ValueError("Upload a CSV or Excel file for the PP Code lookup source.")


def _find_column_index(headers: list[str], aliases: tuple[str, ...], label: str) -> int:
    index = _find_optional_column_index(headers, aliases)
    if index is None:
        raise ValueError(f'Could not find a "{label}" column in the uploaded lookup file.')
    return index


def _find_optional_column_index(headers: list[str], aliases: tuple[str, ...]) -> int | None:
    normalized_headers = [_normalize_header(header) for header in headers]

    for alias in aliases:
        normalized_alias = _normalize_header(alias)
        for index, header in enumerate(normalized_headers):
            if header == normalized_alias:
                return index

    for alias in aliases:
        normalized_alias = _normalize_header(alias)
        for index, header in enumerate(normalized_headers):
            if normalized_alias and normalized_alias in header:
                return index

    return None


def _normalize_header(value) -> str:
    return re.sub(r"[^a-z0-9]+", "", _clean_text(value).lower())


def _normalize_sku(value) -> str:
    return _clean_text(value).upper()


def _normalize_barcode(value) -> str:
    text = _clean_text(value)
    digits_only = re.sub(r"\D+", "", text)
    if digits_only:
        normalized = digits_only.lstrip("0")
        return normalized or "0"
    return text.upper()


def _cell(row: list[object], index: int | None):
    if index is None:
        return ""
    return row[index] if len(row) > index else ""


def _clean_text(value) -> str:
    if value is None:
        return ""
    return str(value).strip()
