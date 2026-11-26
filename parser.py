"""Read the two supplied purchase-order layouts into one common structure."""

import re
from pathlib import Path


def read_file(file_path):
    """Read all source lines as text; conversion happens later in validation."""
    path = Path(file_path)
    if not path.exists():
        raise FileNotFoundError(f"Input file does not exist: {path}")
    if not path.is_file():
        raise ValueError(f"Input path is not a file: {path}")

    lines = path.read_text(encoding="utf-8-sig").splitlines()
    if not any(line.strip() for line in lines):
        raise ValueError(f"Input file is empty: {path.name}")
    return lines


def find_value(pattern, text):
    """Return the first captured value, or an empty string if it is absent."""
    match = re.search(pattern, text, re.IGNORECASE | re.MULTILINE)
    return match.group(1).strip() if match else ""


def find_addresses(lines, left_heading, right_heading):
    """Read side-by-side address columns using the right heading as the split."""
    for index, line in enumerate(lines):
        left = re.search(left_heading, line, re.IGNORECASE)
        right = re.search(right_heading, line, re.IGNORECASE)
        if not (left and right):
            continue

        split_at = right.start()
        left_lines, right_lines = [], []

        for row in lines[index + 1:]:
            if not row.strip() or re.match(r"\s*-{3,}", row):
                if left_lines or right_lines:
                    break
                continue
            if re.match(r"\s*(DPT SKU/UPC|LINE ITEM DETAIL|TOTALS:)", row, re.IGNORECASE):
                break

            left_value = row[:split_at].strip()
            right_value = row[split_at:].strip()
            if left_value:
                left_lines.append(left_value)
            if right_value:
                right_lines.append(right_value)

        return "\n".join(left_lines), "\n".join(right_lines)

    return "", ""


def parse_vendor_a(lines):
    """Parse Vendor A: item details on one line and UPC on its next line."""
    text = "\n".join(lines)
    header = {
        "buyer": find_value(r"BUYER:\s*(.+?)\s{2,}", text),
        "ship_terms": find_value(r"SHIP TERMS:\s*(.+?)\s{2,}", text),
        "po_number": find_value(r"(?<!MASTER )PO#:\s*(\S+)", text),
        "ref_master_po": find_value(r"REF MASTER PO#:\s*(\S+)", text),
        "ship_date": find_value(r"SHIP DATE:\s*(\S+)", text),
        "vendor": "",
        "ship_to": "",
        "bill_to": "",
        "total_cost": find_value(r"^TOTALS:\s+([\d,]+\.\d{3})", text).replace(",", ""),
    }

    vendor = re.search(r"VENDOR\s*\n-+\s*\n\s*\d+\s+(.+)", text, re.IGNORECASE)
    if vendor:
        header["vendor"] = vendor.group(1).strip()

    # Vendor A prints Ship To on the left and Bill To on the right.
    header["ship_to"], header["bill_to"] = find_addresses(
        lines, r"SHIP TO", r"BILL TO"
    )

    # The source has 12 fixed-position item fields. Commas are retained as printed.
    item_pattern = re.compile(
        r"^\s*(\d+)\s+(\d{8})\s+(\S+)\s+(.+?)\s+"
        r"(\S+)\s+(\S+)\s+(\S+)\s+(\S+)\s+(\S+)\s+"
        r"(\S+)\s+(\S+)\s+(\S+)\s*$"
    )
    field_names = [
        "dept", "sku", "vendor_part", "description", "retail", "cost",
        "ext_cost", "cartons", "case_pack", "ext_qty", "cube", "kilograms",
    ]

    items, warnings = [], []
    current_item = None
    in_items = False

    for line_number, line in enumerate(lines, start=1):
        if re.search(r"DPT SKU/UPC", line, re.IGNORECASE):
            in_items = True
            continue
        if re.match(r"\s*TOTALS:", line, re.IGNORECASE):
            in_items = False
            if current_item:
                items.append(current_item)
                current_item = None
            continue
        if not in_items or not line.strip() or re.match(r"\s*-{3,}", line):
            continue

        match = item_pattern.match(line)
        if match:
            if current_item:
                items.append(current_item)
            current_item = dict(zip(field_names, match.groups()))
            current_item.update({
                "upc": "",
                "source_line": line_number,
                "validation_errors": [],
            })
            continue

        # UPC is a separate continuation line in this layout.
        if current_item and not current_item["upc"]:
            upc_match = re.fullmatch(r"\s*(\d{12,14})\s*", line)
            if upc_match:
                current_item["upc"] = upc_match.group(1)
                continue

        warnings.append(f"Unrecognized line {line_number} in Vendor A item section: {line.strip()}")

    if current_item:
        items.append(current_item)
    if not items:
        raise ValueError("Vendor A layout was detected, but no line items were parsed")

    return {"header": header, "items": items, "warnings": warnings}


def parse_vendor_b(lines):
    """Parse Vendor B: labeled fields, with UPC inline on the SKU line."""
    text = "\n".join(lines)
    header = {
        "buyer": find_value(r"BUYER\s*:\s*([^\n]+)", text),
        "ship_terms": find_value(r"SHIP TERMS\s*:\s*([^\n]+)", text),
        "po_number": find_value(r"PO NUMBER\s*:\s*(\S+)", text),
        "ref_master_po": find_value(r"REF PO\s*:\s*(\S+)", text),
        "ship_date": find_value(r"SHIP DATE\s*:\s*(\S+)", text),
        "vendor": find_value(r"VENDOR NAME\s*:\s*(.+?)\s*$", text),
        "ship_to": "",
        "bill_to": "",
        "total_cost": find_value(r"TOTALS:.*?EXT COST\s+([\d,]+\.\d{3})", text),
    }

    # Vendor B reverses the address order: Bill To is on the left.
    header["bill_to"], header["ship_to"] = find_addresses(
        lines, r"BILL TO", r"SHIP TO"
    )

    items, warnings = [], []
    for index, line in enumerate(lines):
        sku_match = re.search(
            r"SKU:\s*(\d+)\s+UPC:\s*(\d+)\s+DEPT:\s*(\d+)\s+"
            r"VENDOR PART#:\s*(\S+)",
            line,
            re.IGNORECASE,
        )
        if not sku_match:
            continue

        if index + 2 >= len(lines):
            raise ValueError(f"Incomplete Vendor B item starting on line {index + 1}")

        description = find_value(r"DESC:\s*(.+)", lines[index + 1])
        values = {
            key.upper(): value
            for key, value in re.findall(
                r"(RETAIL|COST|CARTONS|CASE PACK|EXT QTY|EXT COST|CUBE|KG):\s*([^\s]+)",
                lines[index + 2],
                re.IGNORECASE,
            )
        }

        required = {"RETAIL", "COST", "CARTONS", "CASE PACK", "EXT QTY", "EXT COST", "CUBE", "KG"}
        if not description or not required.issubset(values):
            raise ValueError(f"Incomplete Vendor B item starting on line {index + 1}")

        items.append({
            "sku": sku_match.group(1),
            "upc": sku_match.group(2),
            "dept": sku_match.group(3),
            "vendor_part": sku_match.group(4),
            "description": description,
            "retail": values["RETAIL"],
            "cost": values["COST"],
            "cartons": values["CARTONS"],
            "case_pack": values["CASE PACK"],
            "ext_qty": values["EXT QTY"],
            "ext_cost": values["EXT COST"],
            "cube": values["CUBE"],
            "kilograms": values["KG"],
            "source_line": index + 1,
            "validation_errors": [],
        })

    # Keep unexpected text inside the item section visible in the log.
    in_item_section = False
    for line_number, line in enumerate(lines, start=1):
        if re.search(r"LINE ITEM DETAIL", line, re.IGNORECASE):
            in_item_section = True
            continue
        if re.match(r"\s*TOTALS:", line, re.IGNORECASE):
            in_item_section = False
            continue
        if not in_item_section or not line.strip():
            continue
        if (re.search(r"SKU:", line, re.IGNORECASE)
                or re.search(r"DESC:", line, re.IGNORECASE)
                or re.search(r"RETAIL:", line, re.IGNORECASE)):
            continue
        warnings.append(
            f"Unrecognized line {line_number} in Vendor B item section: {line.strip()}"
        )

    if not items:
        raise ValueError("Vendor B layout was detected, but no line items were parsed")
    return {"header": header, "items": items, "warnings": warnings}


def parse_purchase_order(file_path):
    """Detect a supported layout and return normalized purchase-order data."""
    lines = read_file(file_path)
    text = "\n".join(lines)

    if re.search(r"DPT SKU/UPC", text, re.IGNORECASE):
        order = parse_vendor_a(lines)
        order["vendor_layout"] = "vendor_a"
    elif re.search(r"PO NUMBER", text, re.IGNORECASE) and re.search(r"SKU:", text, re.IGNORECASE):
        order = parse_vendor_b(lines)
        order["vendor_layout"] = "vendor_b"
    else:
        raise ValueError("Unsupported purchase-order layout")

    order["source_file"] = Path(file_path).name
    return order
