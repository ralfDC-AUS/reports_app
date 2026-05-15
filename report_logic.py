from __future__ import annotations

import csv
import io
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable

from openpyxl import Workbook, load_workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.worksheet import Worksheet

from settings_store import load_settings


REPORT_HEADERS = [
    "Code",
    "Product",
    "Qty Sold",
    "SOH",
    "Supplier",
    "Barcode",
    "Warehouse Total Stock",
    "Available From",
    "Supplier Stock",
    "Cheapest Supplier",
    "Lowest Cost",
]
GENERATED_DIR = Path(__file__).resolve().parent / "generated"
WAREHOUSE_SUPPLIER_COLUMNS = {
    "Calvista": 4,
    "Claredale": 5,
    "Fleshlight": 6,
    "Lonbrook": 7,
    "Love in Leather": 8,
    "Windsor": 9,
}
WAREHOUSE_FEED_CONFIG = {
    "Calvista": {"sheet": "Calvista", "barcode_col": 3, "price_col": 30},
    "Claredale": {"sheet": "Claredale", "barcode_col": 2, "price_col": 9},
    "Fleshlight": {"sheet": "Fleshlight", "barcode_col": 7, "price_col": 17},
    "Lonbrook": {"sheet": "Lonbrook", "barcode_col": 6, "price_col": 4},
    "Love in Leather": {"sheet": "Love in Leather", "barcode_col": 2, "price_col": 3},
    "Windsor": {"sheet": "Windsor", "barcode_col": 23, "price_col": 19},
}
_WAREHOUSE_LOOKUP_CACHE: dict[str, object] = {
    "path": None,
    "mtime": None,
    "lookup": {},
}


def excluded_codes() -> set[str]:
    settings = load_settings()
    return {code.strip() for code in settings["products_sold"]["excluded_codes"] if code.strip()}


@dataclass
class ReportRow:
    code: str
    product: str
    qty_sold: float
    soh: float | int
    supplier: str
    barcode: str
    warehouse_total_stock: float | int = 0
    available_from: str = "0"
    supplier_stock: str = "0"
    cheapest_supplier: str = "0"
    lowest_cost: float | int | str = "0"

    def as_list(self) -> list[object]:
        return [
            self.code,
            self.product,
            self.qty_sold,
            self.soh,
            self.supplier,
            self.barcode,
            self.warehouse_total_stock,
            self.available_from,
            self.supplier_stock,
            self.cheapest_supplier,
            self.lowest_cost,
        ]

    def compare_key(self) -> tuple[str, str]:
        return (self.code, self.product)


def generate_report(
    sheet_file,
    sheet2_file,
    stocktake_file,
    progress_callback=None,
) -> list[ReportRow]:
    rows, _ = generate_report_with_diagnostics(sheet_file, sheet2_file, stocktake_file, progress_callback=progress_callback)
    return rows


def generate_report_with_diagnostics(
    sheet_file,
    sheet2_file,
    stocktake_file,
    progress_callback=None,
) -> tuple[list[ReportRow], dict[str, object]]:
    if progress_callback:
        progress_callback(
            {
                "label": "Checking your files...",
                "detail": "Making sure everything you uploaded is ready to use.",
                "percent": 10,
            }
        )
    sales_sheet = _load_named_or_first_sheet(sheet_file, "Sheet")
    _validate_sales_sheet(sales_sheet)
    if progress_callback:
        progress_callback(
            {
                "label": "Reading your sales report...",
                "detail": "Looking through the sold products and quantities.",
                "percent": 28,
            }
        )
    soh_lookup = _parse_stocktake_file(stocktake_file)
    if progress_callback:
        progress_callback(
            {
                "label": "Reading your stock file...",
                "detail": "Checking the stock levels for each product.",
                "percent": 46,
            }
        )
    reference_lookup = _build_reference_lookup_from_file(sheet2_file)
    if progress_callback:
        progress_callback(
            {
                "label": "Looking up product details...",
                "detail": "Matching supplier and barcode information.",
                "percent": 58,
            }
        )
    if progress_callback:
        progress_callback(
            {
                "label": "Checking supplier availability...",
                "detail": "Looking at where each product can currently be purchased.",
                "percent": 72,
            }
        )
    warehouse_lookup = _build_warehouse_supplier_lookup()
    if progress_callback:
        progress_callback(
            {
                "label": "Preparing your report data...",
                "detail": "Combining your sales, stock, and supplier information.",
                "percent": 84,
            }
        )
    ignored_codes = excluded_codes()

    grouped: dict[tuple[str, str], float] = {}
    for row in sales_sheet.iter_rows(min_row=2, values_only=True):
        code = _clean_text(_cell(row, 0))
        product = _clean_text(_cell(row, 1))
        qty = _to_number(_cell(row, 2))

        if not code or code in {"Code", "Grand Total"} or code in ignored_codes:
            continue
        if not product:
            continue

        key = (code, product)
        grouped[key] = grouped.get(key, 0) + qty

    rows: list[ReportRow] = []
    for (code, product), qty_sold in grouped.items():
        ref = reference_lookup.get(code, {})
        supplier = _clean_text(ref.get("supplier")) or "0"
        barcode = _stringify_barcode(ref.get("barcode")) or "0"
        soh = soh_lookup.get(code, 0)
        warehouse = warehouse_lookup.get(_normalize_barcode(barcode), {})

        rows.append(
            ReportRow(
                code=code,
                product=product,
                qty_sold=_normalize_number(qty_sold),
                soh=_normalize_number(soh),
                supplier=supplier,
                barcode=barcode,
                warehouse_total_stock=warehouse.get("warehouse_total_stock", 0),
                available_from=warehouse.get("available_from", "0"),
                supplier_stock=warehouse.get("supplier_stock", "0"),
                cheapest_supplier=warehouse.get("cheapest_supplier", "0"),
                lowest_cost=warehouse.get("lowest_cost", "0"),
            )
        )

    matched_soh_count = sum(1 for row in rows if row.code in soh_lookup)
    warehouse_match_count = sum(1 for row in rows if row.available_from != "0")
    multi_supplier_count = sum(1 for row in rows if "," in row.available_from)
    zero_soh_count = sum(1 for row in rows if _to_number(row.soh) <= 0)
    purchase_ready_zero_soh_count = sum(1 for row in rows if _to_number(row.soh) <= 0 and row.available_from != "0")
    no_supplier_availability_count = sum(1 for row in rows if row.available_from == "0")
    rows.sort(
        key=lambda row: (
            _supplier_sort_bucket(row.supplier),
            row.supplier,
            _sort_number(row.soh),
            row.code,
            row.product,
        )
    )
    diagnostics = {
        "sales_group_count": len(rows),
        "soh_code_count": len(soh_lookup),
        "matched_soh_count": matched_soh_count,
        "has_soh_matches": matched_soh_count > 0,
        "warehouse_match_count": warehouse_match_count,
        "multi_supplier_count": multi_supplier_count,
        "zero_soh_count": zero_soh_count,
        "purchase_ready_zero_soh_count": purchase_ready_zero_soh_count,
        "no_supplier_availability_count": no_supplier_availability_count,
        "warehouse_source_name": _latest_warehouse_workbook_path().name if _latest_warehouse_workbook_path() else "",
    }
    return rows, diagnostics


def build_workbook(rows: Iterable[ReportRow]) -> Workbook:
    rows = list(rows)
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Products Sold"
    sheet.append(REPORT_HEADERS)

    for row in rows:
        sheet.append(row.as_list())

    workbook.properties.creator = "Products Sold Report Builder"
    workbook.properties.title = "Products Sold Report"
    workbook.properties.subject = "Cin7 Products Sold export"
    workbook.properties.description = "Generated products sold report with SOH, supplier, barcode, and warehouse supplier availability lookups."

    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = f"A1:K{sheet.max_row}"
    sheet.sheet_view.showGridLines = False

    header_fill = PatternFill(fill_type="solid", fgColor="0F766E")
    purchase_header_fill = PatternFill(fill_type="solid", fgColor="155E75")
    header_font = Font(bold=True, color="FFFFFF")
    header_alignment = Alignment(horizontal="center", vertical="center")
    thin_border = Border(
        left=Side(style="thin", color="D7E2E8"),
        right=Side(style="thin", color="D7E2E8"),
        top=Side(style="thin", color="D7E2E8"),
        bottom=Side(style="thin", color="D7E2E8"),
    )
    zebra_fill = PatternFill(fill_type="solid", fgColor="F8FBFD")
    multi_supplier_fill = PatternFill(fill_type="solid", fgColor="E0F2FE")
    purchase_ready_fill = PatternFill(fill_type="solid", fgColor="FEF3C7")
    purchase_ready_font = Font(color="92400E", bold=True)

    for cell in sheet[1]:
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment
        cell.border = thin_border
    for cell in sheet[1][6:11]:
        cell.fill = purchase_header_fill

    for row_index, row_data in enumerate(rows, start=2):
        if row_index % 2 == 0:
            for cell in sheet[row_index]:
                cell.fill = zebra_fill

        sheet[f"A{row_index}"].alignment = Alignment(vertical="top")
        sheet[f"B{row_index}"].alignment = Alignment(wrap_text=True, vertical="top")
        sheet[f"C{row_index}"].alignment = Alignment(horizontal="center", vertical="top")
        sheet[f"D{row_index}"].alignment = Alignment(horizontal="center", vertical="top")
        sheet[f"E{row_index}"].alignment = Alignment(vertical="top")
        sheet[f"F{row_index}"].alignment = Alignment(horizontal="center", vertical="top")
        sheet[f"G{row_index}"].alignment = Alignment(horizontal="center", vertical="top")
        sheet[f"H{row_index}"].alignment = Alignment(vertical="top")
        sheet[f"I{row_index}"].alignment = Alignment(vertical="top")
        sheet[f"J{row_index}"].alignment = Alignment(vertical="top")
        sheet[f"K{row_index}"].alignment = Alignment(horizontal="center", vertical="top")

        for cell in sheet[row_index]:
            cell.border = thin_border

        sheet[f"C{row_index}"].number_format = "0.00"
        sheet[f"D{row_index}"].number_format = "0.00"
        sheet[f"G{row_index}"].number_format = "0.00"
        sheet[f"K{row_index}"].number_format = "0.00"

        if "," in row_data.available_from:
            for column in "HIJK":
                sheet[f"{column}{row_index}"].fill = multi_supplier_fill

        if _to_number(row_data.soh) <= 0 and row_data.available_from != "0":
            for column in "GHIJK":
                sheet[f"{column}{row_index}"].fill = purchase_ready_fill
                sheet[f"{column}{row_index}"].font = purchase_ready_font

    column_widths = {
        "A": 34,
        "B": 64,
        "C": 12,
        "D": 12,
        "E": 24,
        "F": 20,
        "G": 18,
        "H": 28,
        "I": 34,
        "J": 22,
        "K": 14,
    }
    for column, width in column_widths.items():
        sheet.column_dimensions[column].width = width

    sheet.row_dimensions[1].height = 24

    if sheet.max_row >= 2:
        zero_fill = PatternFill(fill_type="solid", fgColor="FDE7E9")
        zero_font = Font(color="B42318", bold=True)
        sheet.conditional_formatting.add(
            f"D2:D{sheet.max_row}",
            CellIsRule(operator="equal", formula=["0"], fill=zero_fill, font=zero_font),
        )

    sheet.print_title_rows = "1:1"
    sheet.page_setup.fitToWidth = 1
    sheet.page_margins.left = 0.3
    sheet.page_margins.right = 0.3
    sheet.page_margins.top = 0.5
    sheet.page_margins.bottom = 0.5

    return workbook


def workbook_to_bytes(workbook: Workbook) -> bytes:
    output = io.BytesIO()
    workbook.save(output)
    return output.getvalue()


def compare_with_sample(sample_file, generated_rows: list[ReportRow]) -> dict[str, object]:
    sample_sheet = _load_named_or_first_sheet(sample_file, "Products Sold")
    raw_sample_rows = _read_report_rows(sample_sheet)
    sample_rows = _aggregate_report_rows(raw_sample_rows)

    generated_by_key = {row.compare_key(): row for row in generated_rows}
    sample_by_key = {row.compare_key(): row for row in sample_rows}

    missing_from_generated = [sample_by_key[key] for key in sample_by_key.keys() - generated_by_key.keys()]
    extra_in_generated = [generated_by_key[key] for key in generated_by_key.keys() - sample_by_key.keys()]

    value_mismatches = []
    for key in sample_by_key.keys() & generated_by_key.keys():
        sample_row = sample_by_key[key]
        generated_row = generated_by_key[key]
        differences = {}
        if _normalize_number(sample_row.qty_sold) != _normalize_number(generated_row.qty_sold):
            differences["qty_sold"] = (sample_row.qty_sold, generated_row.qty_sold)
        if _normalize_number(sample_row.soh) != _normalize_number(generated_row.soh):
            differences["soh"] = (sample_row.soh, generated_row.soh)
        if _clean_text(sample_row.supplier) != _clean_text(generated_row.supplier):
            differences["supplier"] = (sample_row.supplier, generated_row.supplier)
        if _clean_text(sample_row.barcode) != _clean_text(generated_row.barcode):
            differences["barcode"] = (sample_row.barcode, generated_row.barcode)
        if differences:
            value_mismatches.append(
                {
                    "key": key,
                    "sample": sample_row,
                    "generated": generated_row,
                    "differences": differences,
                }
            )

    return {
        "sample_count": len(sample_rows),
        "raw_sample_count": len(raw_sample_rows),
        "generated_count": len(generated_rows),
        "missing_from_generated": sorted(missing_from_generated, key=lambda row: row.compare_key()),
        "extra_in_generated": sorted(extra_in_generated, key=lambda row: row.compare_key()),
        "value_mismatches": sorted(value_mismatches, key=lambda item: item["key"]),
        "matches_exactly": not missing_from_generated and not extra_in_generated and not value_mismatches,
    }


def _load_named_or_first_sheet(file_obj, preferred_title: str) -> Worksheet:
    try:
        workbook = load_workbook(file_obj, data_only=True)
    except Exception as exc:  # noqa: BLE001
        raise ValueError("One of the uploaded Excel files could not be opened. Please export it again from Cin7 and try once more.") from exc
    if preferred_title in workbook.sheetnames:
        return workbook[preferred_title]
    return workbook[workbook.sheetnames[0]]


def _build_reference_lookup_from_file(file_obj) -> dict[str, dict[str, object]]:
    filename = getattr(file_obj, "filename", "") or getattr(file_obj, "name", "")
    suffix = Path(filename).suffix.lower()
    if hasattr(file_obj, "seek"):
        file_obj.seek(0)

    if suffix == ".csv":
        return _build_reference_lookup_from_csv(file_obj)

    reference_sheet = _load_named_or_first_sheet(file_obj, "Sheet2")
    return _build_reference_lookup(reference_sheet)


def _build_reference_lookup(sheet: Worksheet) -> dict[str, dict[str, object]]:
    lookup: dict[str, dict[str, object]] = {}
    header = [(_clean_text(cell.value)).lower() for cell in next(sheet.iter_rows(min_row=1, max_row=1), [])]
    if len(header) < 6:
        raise ValueError("The saved Product Export in Settings does not have the expected Cin7 layout. Please re-export it from Cin7 Products.")
    for row in sheet.iter_rows(min_row=2, values_only=True):
        code = _clean_text(_cell(row, 4))
        if not code:
            continue
        lookup[code] = {
            "supplier": _cell(row, 2),
            "barcode": _cell(row, 5),
        }
    if not lookup:
        raise ValueError("The saved Product Export in Settings looks empty. Please export it again from Cin7 Products.")
    return lookup


def _build_reference_lookup_from_csv(file_obj) -> dict[str, dict[str, object]]:
    try:
        raw_bytes = file_obj.read()
    except Exception as exc:  # noqa: BLE001
        raise ValueError("The saved Product Export in Settings could not be read. Please upload it again in Settings.") from exc
    if hasattr(file_obj, "seek"):
        file_obj.seek(0)

    decoded = raw_bytes.decode("utf-8-sig", errors="replace")
    reader = csv.reader(io.StringIO(decoded))

    lookup: dict[str, dict[str, object]] = {}
    header = next(reader, None) or []
    if len(header) < 6:
        raise ValueError("The saved Product Export in Settings does not have the expected Cin7 layout. Please re-export it from Cin7 Products.")
    for row in reader:
        code = _clean_text(_cell(row, 4))
        if not code:
            continue
        lookup[code] = {
            "supplier": _cell(row, 2),
            "barcode": _cell(row, 5),
        }
    if not lookup:
        raise ValueError("The saved Product Export in Settings looks empty. Please export it again from Cin7 Products.")
    return lookup


def _build_warehouse_supplier_lookup() -> dict[str, dict[str, object]]:
    workbook_path = _latest_warehouse_workbook_path()
    if not workbook_path:
        raise ValueError("No Warehouse SOH Update file was found. Run Warehouse SOH Update first, then generate this report again.")

    mtime = workbook_path.stat().st_mtime
    if _WAREHOUSE_LOOKUP_CACHE["path"] == str(workbook_path) and _WAREHOUSE_LOOKUP_CACHE["mtime"] == mtime:
        return dict(_WAREHOUSE_LOOKUP_CACHE["lookup"])

    workbook = load_workbook(workbook_path, data_only=True)
    if "Cin7" not in workbook.sheetnames:
        raise ValueError("The latest Warehouse SOH Update file is missing the Cin7 sheet. Please generate it again before running this report.")

    price_lookup = _build_supplier_price_lookup(workbook)
    cin7_sheet = workbook["Cin7"]
    lookup: dict[str, dict[str, object]] = {}
    for values in cin7_sheet.iter_rows(min_row=2, values_only=True):
        row = list(values)
        barcode = _normalize_barcode(_cell(row, 1))
        if not barcode:
            continue

        available: list[tuple[str, float]] = []
        for supplier, column_index in WAREHOUSE_SUPPLIER_COLUMNS.items():
            qty = _to_number(_cell(row, column_index))
            if qty > 0:
                available.append((supplier, qty))

        lowest_cost = None
        cheapest_supplier = "0"
        for supplier, _qty in available:
            price = price_lookup.get(supplier, {}).get(barcode)
            if price is None:
                continue
            if lowest_cost is None or price < lowest_cost:
                lowest_cost = price
                cheapest_supplier = supplier

        lookup[barcode] = {
            "warehouse_total_stock": _normalize_number(_to_number(_cell(row, 3))),
            "available_from": ", ".join(supplier for supplier, _qty in available) or "0",
            "supplier_stock": ", ".join(
                f"{supplier}: {_format_display_number(qty)}" for supplier, qty in available
            )
            or "0",
            "cheapest_supplier": cheapest_supplier,
            "lowest_cost": _format_display_number(lowest_cost) if lowest_cost is not None else "0",
        }
    _WAREHOUSE_LOOKUP_CACHE["path"] = str(workbook_path)
    _WAREHOUSE_LOOKUP_CACHE["mtime"] = mtime
    _WAREHOUSE_LOOKUP_CACHE["lookup"] = dict(lookup)
    return lookup


def _build_supplier_price_lookup(workbook) -> dict[str, dict[str, float]]:
    lookup: dict[str, dict[str, float]] = {}
    for supplier, config in WAREHOUSE_FEED_CONFIG.items():
        if config["sheet"] not in workbook.sheetnames:
            lookup[supplier] = {}
            continue
        ws = workbook[config["sheet"]]
        supplier_prices: dict[str, float] = {}
        for values in ws.iter_rows(min_row=2, values_only=True):
            row = list(values)
            barcode = _normalize_barcode(_cell(row, config["barcode_col"]))
            if not barcode:
                continue
            price = _to_number(_cell(row, config["price_col"]))
            if price <= 0:
                continue
            if barcode not in supplier_prices or price < supplier_prices[barcode]:
                supplier_prices[barcode] = price
        lookup[supplier] = supplier_prices
    return lookup


def _latest_warehouse_workbook_path() -> Path | None:
    candidates = sorted(GENERATED_DIR.glob("*SOH Update.xlsx"), key=lambda path: path.stat().st_mtime, reverse=True)
    return candidates[0] if candidates else None


def _parse_stocktake_file(file_obj) -> dict[str, float]:
    lookup: dict[str, float] = {}
    filename = getattr(file_obj, "filename", "") or getattr(file_obj, "name", "")
    suffix = Path(filename).suffix.lower()
    if hasattr(file_obj, "seek"):
        file_obj.seek(0)

    if suffix == ".csv":
        return _parse_stocktake_csv(file_obj)

    workbook = load_workbook(file_obj, data_only=True)
    sheet = workbook[workbook.sheetnames[0]]
    header = [(_clean_text(cell.value)).lower() for cell in next(sheet.iter_rows(min_row=1, max_row=1), [])]
    if len(header) < 21:
        raise ValueError("The Cin7 Stock File does not have enough columns. Please upload the Export Stock file from Cin7 Products.")
    if header and header[0] not in {"code", ""}:
        raise ValueError("The Cin7 Stock File does not start with the Code column in column A. Please upload the Export Stock file from Cin7 Products.")
    if _clean_text(_cell(header, 20)).lower() != "adultsmartkogarah":
        raise ValueError("The Cin7 Stock File must have AdultsmartKogarah in column U. Please upload the Export Stock file from Cin7 Products.")
    for row in sheet.iter_rows(min_row=2, values_only=True):
        code = _clean_text(_cell(row, 0))
        if not code or code == "Code":
            continue
        lookup[code] = _to_number(_cell(row, 20))
    if not lookup:
        raise ValueError("The Cin7 Stock File looks empty. Please export it again from Cin7 Products.")
    return lookup


def _parse_stocktake_csv(file_obj) -> dict[str, float]:
    lookup: dict[str, float] = {}
    raw_bytes = file_obj.read()
    if hasattr(file_obj, "seek"):
        file_obj.seek(0)

    cleaned = raw_bytes.decode("utf-8-sig", errors="replace").strip()
    if not cleaned:
        return lookup

    dialect = csv.excel_tab
    sample = cleaned[:1024]
    try:
        guessed = csv.Sniffer().sniff(sample, delimiters=",\t;")
        dialect = guessed
    except csv.Error:
        pass

    reader = csv.reader(io.StringIO(cleaned), dialect)
    header_checked = False
    for index, row in enumerate(reader):
        if not row:
            continue
        if not header_checked:
            header_checked = True
            if len(row) < 21:
                raise ValueError("The Cin7 Stock File does not have enough columns. Please upload the Export Stock file from Cin7 Products.")
            if _clean_text(_cell(row, 0)).lower() not in {"code", ""}:
                raise ValueError("The Cin7 Stock File does not start with the Code column in column A. Please upload the Export Stock file from Cin7 Products.")
            if _clean_text(_cell(row, 20)).lower() != "adultsmartkogarah":
                raise ValueError("The Cin7 Stock File must have AdultsmartKogarah in column U. Please upload the Export Stock file from Cin7 Products.")
        code = _clean_text(_cell(row, 0))
        if not code or (index == 0 and code == "Code"):
            continue
        lookup[code] = _to_number(_cell(row, 20))
    if not lookup:
        raise ValueError("The Cin7 Stock File looks empty. Please export it again from Cin7 Products.")
    return lookup


def _validate_sales_sheet(sheet: Worksheet) -> None:
    header = [(_clean_text(cell.value)).lower() for cell in next(sheet.iter_rows(min_row=1, max_row=1), [])]
    if len(header) < 3:
        raise ValueError("The Cin7 Sales Report does not have the expected layout. Please export the Sales By Product report again from Cin7.")
    first_label = header[0]
    second_label = header[1]
    if first_label and "code" not in first_label:
        raise ValueError("The Cin7 Sales Report must have Code in the first column. Please export the Sales By Product report again from Cin7.")
    if second_label and "product" not in second_label:
        raise ValueError("The Cin7 Sales Report must have Product in the second column. Please export the Sales By Product report again from Cin7.")


def _read_report_rows(sheet: Worksheet) -> list[ReportRow]:
    rows: list[ReportRow] = []
    for values in sheet.iter_rows(min_row=2, values_only=True):
        code = _clean_text(_cell(values, 0))
        product = _clean_text(_cell(values, 1))
        if not code or code == "Code":
            continue
        rows.append(
            ReportRow(
                code=code,
                product=product,
                qty_sold=_to_number(_cell(values, 2)),
                soh=_to_number(_cell(values, 3)),
                supplier=_clean_text(_cell(values, 4)),
                barcode=_stringify_barcode(_cell(values, 5)),
            )
        )
    return rows


def _aggregate_report_rows(rows: list[ReportRow]) -> list[ReportRow]:
    grouped: dict[tuple[str, str], ReportRow] = {}
    for row in rows:
        key = row.compare_key()
        if key not in grouped:
            grouped[key] = ReportRow(
                code=row.code,
                product=row.product,
                qty_sold=_normalize_number(row.qty_sold),
                soh=_normalize_number(row.soh),
                supplier=row.supplier,
                barcode=row.barcode,
            )
            continue

        grouped_row = grouped[key]
        grouped_row.qty_sold = _normalize_number(_to_number(grouped_row.qty_sold) + _to_number(row.qty_sold))
        if not _clean_text(grouped_row.supplier) and _clean_text(row.supplier):
            grouped_row.supplier = row.supplier
        if not _clean_text(grouped_row.barcode) and _clean_text(row.barcode):
            grouped_row.barcode = row.barcode
        if _to_number(grouped_row.soh) == 0 and _to_number(row.soh) != 0:
            grouped_row.soh = _normalize_number(row.soh)

    return sorted(grouped.values(), key=lambda row: row.compare_key())


def _cell(row, index: int):
    return row[index] if len(row) > index else None


def _clean_text(value) -> str:
    if value is None:
        return ""
    return str(value).strip()


def _to_number(value) -> float:
    if value in (None, "", '""'):
        return 0.0
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip().replace(",", "").replace("$", "")
    if not text:
        return 0.0
    try:
        return float(text)
    except ValueError:
        return 0.0


def _normalize_number(value):
    number = _to_number(value)
    if number.is_integer():
        return int(number)
    return round(number, 4)


def _sort_number(value) -> float:
    return _to_number(value)


def _supplier_sort_bucket(value: str) -> int:
    return 1 if _clean_text(value) == "0" else 0


def _stringify_barcode(value) -> str:
    if value in (None, ""):
        return ""
    if isinstance(value, int):
        return str(value)
    if isinstance(value, float):
        if value.is_integer():
            return str(int(value))
        return format(value, ".15g")
    return str(value).strip()


def _normalize_barcode(value) -> str:
    text = _stringify_barcode(value)
    if not text:
        return ""
    if text.endswith(".0"):
        text = text[:-2]
    if text.isdigit():
        stripped = text.lstrip("0")
        return stripped or "0"
    return text


def _format_display_number(value):
    if value in (None, ""):
        return "0"
    return _normalize_number(value)
