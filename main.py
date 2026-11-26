"""Run the purchase-order ETL: parse, validate, load SQLite and write Excel."""

import argparse
import logging
import re
from pathlib import Path
from decimal import Decimal, InvalidOperation

from openpyxl import load_workbook

from database import initialize_database, load_order
from parser import parse_purchase_order
from validation import validate_order


ROOT = Path(__file__).resolve().parent
RAW_DIR = ROOT / "data" / "raw"
TEMPLATE = ROOT / "output_template_blank.xlsx"
OUTPUT = ROOT / "data" / "output" / "purchase_orders_output.xlsx"
DB = ROOT / "data" / "purchase_orders.db"
LOG = ROOT / "logs" / "pipeline.log"

# Exact template column order mapped to the normalized parser field names.
FIELDS = {
    "FILENAME": "filename", "BUYER": "buyer", "SHIP TERMS": "ship_terms",
    "PO#": "po_number", "REF MASTER PO#": "ref_master_po", "SHIP DATE": "ship_date",
    "VENDOR": "vendor", "SHIP TO": "ship_to", "BILL TO": "bill_to", "Dept": "dept",
    "SKU": "sku", "UPC": "upc", "Vendor Part #": "vendor_part",
    "Description": "description", "Retail": "retail", "Cost": "cost",
    "EXT Cost": "ext_cost", "CTNS": "cartons", "CSPK": "case_pack",
    "EXT QTY": "ext_qty", "Cube": "cube", "Kilograms": "kilograms",
    "Total Cost": "total_cost",
}

# Keep identifiers and dates as text so leading zeroes are not lost in Excel.
TEXT_COLUMNS = {
    "FILENAME", "BUYER", "SHIP TERMS", "PO#", "REF MASTER PO#", "SHIP DATE",
    "VENDOR", "SHIP TO", "BILL TO", "SKU", "UPC", "Vendor Part #", "Description",
}
INTEGER_COLUMNS = {"Dept", "CTNS", "CSPK", "EXT QTY"}


def excel_value(column, value):
    """Write clean numbers as numbers, but preserve malformed source text."""
    if value is None or value == "":
        return None
    if column in TEXT_COLUMNS:
        return str(value)
    raw = str(value).strip()

    # COST deliberately rejects commas: the sample value "55,440" is
    # malformed and must remain visible as text, not become the number 55440.
    if column == "Cost" and not re.fullmatch(r"-?\d+(\.\d+)?", raw):
        return raw

    # Other comma-separated values are numeric only when grouping is valid.
    if "," in raw:
        if not re.fullmatch(r"-?\d{1,3}(,\d{3})+(\.\d+)?", raw):
            return raw
        raw = raw.replace(",", "")

    try:
        number = Decimal(raw)
        if not number.is_finite():
            return str(value)
        if column in INTEGER_COLUMNS:
            if number != number.to_integral_value():
                return str(value)
            return int(number)
        return float(number)
    except (InvalidOperation, ValueError, TypeError):
        return str(value)


def write_excel(orders, output_path=OUTPUT):
    """Write the exact PO template plus a separate, reviewer-friendly issue report."""
    if not TEMPLATE.exists():
        raise FileNotFoundError(f"Excel template not found: {TEMPLATE}")

    workbook = load_workbook(TEMPLATE)
    sheet = workbook[workbook.sheetnames[0]]
    sheet.title = "Purchase Orders"
    headings = [cell.value for cell in sheet[1]]
    if headings != list(FIELDS):
        raise ValueError("Template headings/order do not match the required 23 columns")

    # Start below the template header; do not carry over any example data rows.
    if sheet.max_row > 1:
        sheet.delete_rows(2, sheet.max_row - 1)

    # The required purchase-order sheet keeps its original 23 columns and order.
    for order, filename in orders:
        for item in order["items"]:
            record = {**order["header"], **item, "filename": filename}
            row_number = sheet.max_row + 1
            for column_number, heading in enumerate(headings, start=1):
                cell = sheet.cell(row_number, column_number)
                cell.value = excel_value(heading, record.get(FIELDS[heading]))
                if heading in {"SKU", "UPC", "Vendor Part #"}:
                    cell.number_format = "@"
                elif heading in {"Cost", "EXT Cost", "Total Cost"} and isinstance(cell.value, (int, float)):
                    cell.number_format = "0.000"
                elif heading == "Retail" and isinstance(cell.value, (int, float)):
                    cell.number_format = "0.00"
                elif heading == "Cube" and isinstance(cell.value, (int, float)):
                    cell.number_format = "0.0000"
                elif heading == "Kilograms" and isinstance(cell.value, (int, float)):
                    cell.number_format = "0.00"

    # A second sheet makes every validation issue visible without changing the
    # assignment's required 23-column output sheet.
    report = workbook.create_sheet("Validation Report")
    report_headings = ["Source File", "PO#", "Vendor", "SKU", "Source Line", "Issue", "Status"]
    report.append(report_headings)

    for order, filename in orders:
        header = order["header"]
        for item in order["items"]:
            for issue in item.get("validation_errors", []):
                report.append([
                    filename,
                    header.get("po_number", ""),
                    header.get("vendor", ""),
                    item.get("sku", ""),
                    item.get("source_line", ""),
                    issue,
                    "REVIEW",
                ])

        # PO total checks are order-level warnings, so they appear once with no SKU.
        total_check = order.get("po_total_check", "NOT CHECKED")
        if total_check not in ("MATCH", "NOT CHECKED"):
            report.append([
                filename,
                header.get("po_number", ""),
                header.get("vendor", ""),
                "",
                "",
                f"PO total check: {total_check}",
                "REVIEW",
            ])

    # Keep the report easy to scan in Excel; no external styling dependency.
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter

    header_fill = PatternFill(fill_type="solid", fgColor="1F4E78")
    review_fill = PatternFill(fill_type="solid", fgColor="FCE4D6")
    for cell in report[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = header_fill
        cell.alignment = Alignment(vertical="center", wrap_text=True)
    report.freeze_panes = "A2"
    report.auto_filter.ref = report.dimensions
    report_widths = [30, 18, 24, 18, 14, 78, 14]
    for column_number, width in enumerate(report_widths, start=1):
        report.column_dimensions[get_column_letter(column_number)].width = width
    for row in report.iter_rows(min_row=2):
        row[-1].fill = review_fill
        row[-1].font = Font(bold=True, color="9C0006")
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)

    # If no issue exists, leave a clear message instead of an empty-looking tab.
    if report.max_row == 1:
        report.append(["", "", "", "", "", "No validation issues found.", "OK"])

    output_path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output_path)
    logging.info("Excel output created with %d validation report entries: %s", report.max_row - 1, output_path)


def process_file(file_path, db_path=DB):
    """Process one file; raise a clear error if its mandatory PO key is absent."""
    logging.info("Processing file: %s", file_path)
    order = parse_purchase_order(file_path)

    # A PO number is needed to identify the purchase order safely in the database.
    if not order["header"].get("po_number", "").strip():
        raise ValueError("PO number is missing; file was not loaded")

    order = validate_order(order)
    load_order(db_path, order, Path(file_path).name)

    for warning in order.get("warnings", []):
        logging.warning("%s | %s", Path(file_path).name, warning)
    for item in order["items"]:
        for error in item["validation_errors"]:
            logging.warning(
                "%s | source line %s | SKU %s | %s",
                Path(file_path).name, item["source_line"], item.get("sku", ""), error,
            )

    flagged = sum(bool(item["validation_errors"]) for item in order["items"])
    logging.info(
        "%s: %d rows parsed, %d flagged, PO total check: %s",
        Path(file_path).name, len(order["items"]), flagged, order["po_total_check"],
    )
    if order["po_total_check"] not in ("MATCH", "NOT CHECKED"):
        logging.warning("%s | %s", Path(file_path).name, order["po_total_check"])
    return order


def main():
    """Process supplied TXT paths, or every TXT file in data/raw by default."""
    argument_parser = argparse.ArgumentParser(
        description="Parse purchase orders into one Excel workbook and SQLite database."
    )
    argument_parser.add_argument("files", nargs="*", help="Optional TXT file paths")
    args = argument_parser.parse_args()
    paths = [Path(path) for path in args.files] if args.files else sorted(RAW_DIR.glob("*.txt"))

    LOG.parent.mkdir(parents=True, exist_ok=True)
    logging.basicConfig(
        filename=LOG, level=logging.INFO,
        format="%(asctime)s %(levelname)s %(message)s", force=True,
    )

    if not paths:
        print(f"No input TXT files found in {RAW_DIR}")
        logging.error("No input TXT files found")
        return 1

    initialize_database(DB)
    successful_orders = []
    failed_files = 0

    # One bad file is logged; other input files are still allowed to finish.
    for file_path in paths:
        try:
            successful_orders.append((process_file(file_path), file_path.name))
        except Exception as error:
            failed_files += 1
            logging.exception("Failed to process %s: %s", file_path, error)
            print(f"Failed: {file_path} (details in logs/pipeline.log)")

    if successful_orders:
        try:
            write_excel(successful_orders)
        except Exception:
            logging.exception("Excel generation failed")
            print("Excel generation failed (details in logs/pipeline.log)")
            return 1

    total_rows = sum(len(order["items"]) for order, _ in successful_orders)
    flagged_rows = sum(
        bool(item["validation_errors"])
        for order, _ in successful_orders for item in order["items"]
    )
    duplicate_rows = sum(
        any("Duplicate SKU" in error for error in item["validation_errors"])
        for order, _ in successful_orders for item in order["items"]
    )

    print("\nETL run summary")
    print("---------------")
    print(f"Files found: {len(paths)}")
    print(f"Files processed: {len(successful_orders)}")
    print(f"Files failed: {failed_files}")
    print(f"SKU rows loaded: {total_rows}")
    print(f"Rows flagged for review: {flagged_rows}")
    print(f"Rows flagged as duplicate SKUs: {duplicate_rows}")
    if successful_orders:
        print(f"Excel output: {OUTPUT}")
    print(f"SQLite database: {DB}")
    print(f"Log file: {LOG}")

    logging.info(
        "Run summary: files=%d processed=%d failed=%d rows=%d flagged=%d duplicate_rows=%d",
        len(paths), len(successful_orders), failed_files, total_rows, flagged_rows, duplicate_rows,
    )
    return 1 if failed_files else 0


if __name__ == "__main__":
    raise SystemExit(main())
