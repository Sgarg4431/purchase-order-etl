"""SQLite schema and safe, repeatable loading for purchase-order rows."""

import json
import sqlite3
from pathlib import Path


COLUMNS = [
    "filename", "buyer", "ship_terms", "po_number", "ref_master_po", "ship_date",
    "vendor", "ship_to", "bill_to", "dept", "sku", "upc", "vendor_part",
    "description", "retail", "cost", "ext_cost", "cartons", "case_pack", "ext_qty",
    "cube", "kilograms", "total_cost", "expected_ext_qty", "expected_ext_cost",
    "is_valid", "validation_errors", "source_line",
]


def create_table(db):
    """Create the table; source line keeps repeated SKU rows distinct."""
    db.execute("""
        CREATE TABLE IF NOT EXISTS purchase_orders (
            filename TEXT NOT NULL,
            buyer TEXT,
            ship_terms TEXT,
            po_number TEXT NOT NULL,
            ref_master_po TEXT,
            ship_date TEXT,
            vendor TEXT,
            ship_to TEXT,
            bill_to TEXT,
            dept TEXT,
            sku TEXT,
            upc TEXT,
            vendor_part TEXT,
            description TEXT,
            retail TEXT,
            cost TEXT,
            ext_cost TEXT,
            cartons TEXT,
            case_pack TEXT,
            ext_qty TEXT,
            cube TEXT,
            kilograms TEXT,
            total_cost TEXT,
            expected_ext_qty INTEGER,
            expected_ext_cost TEXT,
            is_valid INTEGER NOT NULL,
            validation_errors TEXT NOT NULL,
            source_line INTEGER NOT NULL,
            PRIMARY KEY (filename, po_number, source_line)
        )
    """)


def initialize_database(db_path):
    """Create the database, migrate the old SKU key, and add useful indexes."""
    Path(db_path).parent.mkdir(parents=True, exist_ok=True)
    with sqlite3.connect(db_path) as db:
        db.execute("PRAGMA foreign_keys = ON")
        existing = db.execute(
            "SELECT name FROM sqlite_master WHERE type='table' AND name='purchase_orders'"
        ).fetchone()

        if existing:
            info = db.execute("PRAGMA table_info(purchase_orders)").fetchall()
            old_primary_key = [row[1] for row in sorted(info, key=lambda row: row[5]) if row[5]]
            new_primary_key = ["filename", "po_number", "source_line"]

            # Upgrade databases created by the earlier draft, whose SKU key
            # could overwrite repeated SKU lines in the same purchase order.
            if old_primary_key != new_primary_key:
                db.execute("ALTER TABLE purchase_orders RENAME TO purchase_orders_old")
                create_table(db)
                old_columns = {row[1] for row in db.execute("PRAGMA table_info(purchase_orders_old)")}
                copy_columns = [column for column in COLUMNS if column in old_columns]
                names = ", ".join(copy_columns)
                db.execute(
                    f"INSERT OR IGNORE INTO purchase_orders ({names}) "
                    f"SELECT {names} FROM purchase_orders_old"
                )
                db.execute("DROP TABLE purchase_orders_old")
        else:
            create_table(db)

        # These indexes support common lookups. The primary key is indexed too.
        db.execute("CREATE INDEX IF NOT EXISTS idx_purchase_orders_po ON purchase_orders(po_number)")
        db.execute("CREATE INDEX IF NOT EXISTS idx_purchase_orders_sku ON purchase_orders(sku)")
        db.execute("CREATE INDEX IF NOT EXISTS idx_purchase_orders_valid ON purchase_orders(is_valid)")


def load_order(db_path, order, filename):
    """Replace one source file's previous rows and insert the latest rows atomically."""
    header = order["header"]
    po_number = str(header.get("po_number", "")).strip()
    if not po_number:
        raise ValueError(f"Cannot load {filename}: PO number is missing")

    sql = (
        f"INSERT INTO purchase_orders ({', '.join(COLUMNS)}) "
        f"VALUES ({', '.join('?' for _ in COLUMNS)})"
    )

    # The context manager commits on success and rolls back on any exception.
    with sqlite3.connect(db_path) as db:
        db.execute("DELETE FROM purchase_orders WHERE filename = ?", (filename,))
        for item in order["items"]:
            record = {**header, **item, "filename": filename}
            record["validation_errors"] = json.dumps(item["validation_errors"])
            record["is_valid"] = int(item["is_valid"])
            db.execute(sql, [record.get(column) for column in COLUMNS])

    return len(order["items"])


def count_rows(db_path):
    """Return the current number of loaded line items (used in tests/audits)."""
    with sqlite3.connect(db_path) as db:
        return db.execute("SELECT COUNT(*) FROM purchase_orders").fetchone()[0]
