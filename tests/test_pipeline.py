"""Focused tests for parsing, validation, exact output and repeatable loading."""

import sqlite3
import tempfile
import unittest
from pathlib import Path

from database import COLUMNS, count_rows, initialize_database, load_order
from main import FIELDS, write_excel
from parser import parse_purchase_order
from validation import validate_order


ROOT = Path(__file__).resolve().parents[1]
SAMPLE_A = ROOT / "data" / "raw" / "purchase_order_sample.txt"
SAMPLE_B = ROOT / "data" / "raw" / "purchase_order_sample_2.txt"
TEMPLATE = ROOT / "output_template_blank.xlsx"


class PurchaseOrderPipelineTests(unittest.TestCase):
    def test_both_vendor_formats_parse_all_18_items(self):
        order_a = parse_purchase_order(SAMPLE_A)
        order_b = parse_purchase_order(SAMPLE_B)
        self.assertEqual(order_a["vendor_layout"], "vendor_a")
        self.assertEqual(order_b["vendor_layout"], "vendor_b")
        self.assertEqual(len(order_a["items"]), 12)
        self.assertEqual(len(order_b["items"]), 6)

    def test_deliberately_messy_rows_are_retained_and_flagged(self):
        order = validate_order(parse_purchase_order(SAMPLE_A))
        by_sku = {item["sku"]: item for item in order["items"]}

        missing_upc = by_sku["71097218"]
        self.assertEqual(missing_upc["upc"], "")
        self.assertTrue(any("Missing UPC" in error for error in missing_upc["validation_errors"]))

        wrong_ext_cost = by_sku["71293252"]
        self.assertEqual(wrong_ext_cost["ext_cost"], "4146.080")
        self.assertEqual(wrong_ext_cost["expected_ext_cost"], "4046.080")
        self.assertTrue(any("EXT COST mismatch" in error for error in wrong_ext_cost["validation_errors"]))

        malformed_cost = by_sku["71293276"]
        self.assertEqual(malformed_cost["cost"], "55,440")
        self.assertIsNone(malformed_cost["expected_ext_cost"])
        self.assertTrue(any("Invalid COST" in error for error in malformed_cost["validation_errors"]))

    def test_duplicate_sku_flags_every_occurrence(self):
        order = parse_purchase_order(SAMPLE_B)
        duplicate = dict(order["items"][0])
        duplicate["source_line"] += 1000
        order["items"].append(duplicate)
        validated = validate_order(order)
        matches = [item for item in validated["items"] if item["sku"] == duplicate["sku"]]
        self.assertEqual(len(matches), 2)
        self.assertTrue(all(
            any("Duplicate SKU" in error for error in item["validation_errors"])
            for item in matches
        ))

    def test_load_is_idempotent_and_keeps_repeated_sku_lines(self):
        order = validate_order(parse_purchase_order(SAMPLE_B))
        duplicate = dict(order["items"][0])
        duplicate["source_line"] += 1000
        order["items"].append(duplicate)
        order = validate_order(order)

        with tempfile.TemporaryDirectory() as folder:
            db_path = Path(folder) / "test.db"
            initialize_database(db_path)
            load_order(db_path, order, "same_file.txt")
            self.assertEqual(count_rows(db_path), 7)
            load_order(db_path, order, "same_file.txt")
            self.assertEqual(count_rows(db_path), 7)
            with sqlite3.connect(db_path) as db:
                self.assertEqual(
                    db.execute("SELECT COUNT(*) FROM purchase_orders WHERE sku = ?", (duplicate["sku"],)).fetchone()[0],
                    2,
                )

    def test_excel_uses_exact_23_template_columns_and_18_rows(self):
        orders = [
            (validate_order(parse_purchase_order(SAMPLE_A)), SAMPLE_A.name),
            (validate_order(parse_purchase_order(SAMPLE_B)), SAMPLE_B.name),
        ]
        with tempfile.TemporaryDirectory() as folder:
            output = Path(folder) / "output.xlsx"
            write_excel(orders, output)
            from openpyxl import load_workbook
            workbook = load_workbook(output, read_only=True, data_only=True)
            self.assertEqual(workbook.sheetnames, ["Purchase Orders", "Validation Report"])
            sheet = workbook["Purchase Orders"]
            self.assertEqual([cell.value for cell in sheet[1]], list(FIELDS))
            self.assertEqual(sheet.max_row - 1, 18)
            # The malformed source cost must stay text in Excel, not be coerced.
            cost_column = list(FIELDS).index("Cost") + 1
            sku_column = list(FIELDS).index("SKU") + 1
            malformed_cost_cell = next(
                sheet.cell(row=row, column=cost_column)
                for row in range(2, sheet.max_row + 1)
                if sheet.cell(row=row, column=sku_column).value == "71293276"
            )
            self.assertEqual(malformed_cost_cell.value, "55,440")
            self.assertEqual(malformed_cost_cell.data_type, "s")

            # The separate report contains every row-level issue plus the PO warning.
            report = workbook["Validation Report"]
            self.assertEqual(
                [cell.value for cell in report[1]],
                ["Source File", "PO#", "Vendor", "SKU", "Source Line", "Issue", "Status"],
            )
            report_issues = [report.cell(row=row, column=6).value for row in range(2, report.max_row + 1)]
            self.assertTrue(any("Missing UPC" in issue for issue in report_issues))
            self.assertTrue(any("EXT COST mismatch" in issue for issue in report_issues))
            self.assertTrue(any("Invalid COST" in issue for issue in report_issues))
            self.assertTrue(any("PO total check: MISMATCH" in issue for issue in report_issues))
            self.assertEqual(report.max_row - 1, 4)
            workbook.close()

    def test_old_database_primary_key_is_migrated(self):
        with tempfile.TemporaryDirectory() as folder:
            db_path = Path(folder) / "old.db"
            # Simulate the earlier draft schema that used SKU in the primary key.
            definitions = []
            for column in COLUMNS:
                sql_type = "INTEGER" if column in {"expected_ext_qty", "is_valid", "source_line"} else "TEXT"
                definitions.append(f"{column} {sql_type}")
            with sqlite3.connect(db_path) as db:
                db.execute(
                    "CREATE TABLE purchase_orders (" + ", ".join(definitions)
                    + ", PRIMARY KEY (filename, po_number, sku))"
                )
                row = {column: None for column in COLUMNS}
                row.update({
                    "filename": "old.txt", "po_number": "PO-OLD", "sku": "SKU-1",
                    "source_line": 10, "is_valid": 1, "validation_errors": "[]",
                })
                db.execute(
                    f"INSERT INTO purchase_orders ({', '.join(COLUMNS)}) "
                    f"VALUES ({', '.join('?' for _ in COLUMNS)})",
                    [row[column] for column in COLUMNS],
                )

            initialize_database(db_path)
            with sqlite3.connect(db_path) as db:
                info = db.execute("PRAGMA table_info(purchase_orders)").fetchall()
                primary_key = [row[1] for row in sorted(info, key=lambda item: item[5]) if row[5]]
                self.assertEqual(primary_key, ["filename", "po_number", "source_line"])
                self.assertEqual(db.execute("SELECT COUNT(*) FROM purchase_orders").fetchone()[0], 1)

    def test_invalid_ship_date_is_flagged(self):
        order = parse_purchase_order(SAMPLE_B)
        order["header"]["ship_date"] = "not-a-date"
        order = validate_order(order)
        self.assertTrue(all(
            any("Invalid ship date" in error for error in item["validation_errors"])
            for item in order["items"]
        ))

    def test_missing_po_number_is_not_loaded(self):
        order = validate_order(parse_purchase_order(SAMPLE_B))
        order["header"]["po_number"] = ""
        with tempfile.TemporaryDirectory() as folder:
            db_path = Path(folder) / "test.db"
            initialize_database(db_path)
            with self.assertRaises(ValueError):
                load_order(db_path, order, "missing_po.txt")
            self.assertEqual(count_rows(db_path), 0)


if __name__ == "__main__":
    unittest.main(verbosity=2)
