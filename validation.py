"""Simple data-quality checks; printed source values are never overwritten."""

import re
from datetime import datetime
from decimal import Decimal, InvalidOperation


def to_decimal(value, allow_commas=True):
    """Convert a well-formed numeric string to Decimal; do not guess bad values."""
    if value is None or str(value).strip() == "":
        return None

    raw = str(value).strip()
    if "," in raw:
        if not allow_commas or not re.fullmatch(r"-?\d{1,3}(,\d{3})+(\.\d+)?", raw):
            return None
        raw = raw.replace(",", "")

    try:
        number = Decimal(raw)
        return number if number.is_finite() else None
    except (InvalidOperation, ValueError):
        return None


def validate_order(order):
    """Add row-level validation details and a PO-level total comparison."""
    # Count first so every occurrence of a repeated SKU can be flagged.
    sku_counts = {}
    for item in order["items"]:
        sku = str(item.get("sku", "")).strip()
        if sku:
            sku_counts[sku] = sku_counts.get(sku, 0) + 1

    printed_cost_total = Decimal("0")
    all_printed_costs_valid = True

    # Check the PO-level fields once, then attach issues to each output row so
    # they remain visible in SQLite even though the Excel template is fixed.
    header_errors = []
    if not str(order["header"].get("vendor", "")).strip():
        header_errors.append("Missing vendor")

    ship_date = str(order["header"].get("ship_date", "")).strip()
    if not ship_date:
        header_errors.append("Missing ship date")
    else:
        valid_date = False
        for date_format in ("%m/%d/%y", "%m/%d/%Y", "%Y-%m-%d"):
            try:
                datetime.strptime(ship_date, date_format)
                valid_date = True
                break
            except ValueError:
                continue
        if not valid_date:
            header_errors.append(f"Invalid ship date '{ship_date}'")

    for item in order["items"]:
        errors = list(item.get("validation_errors", [])) + header_errors
        sku = str(item.get("sku", "")).strip()

        # Required item values: UPC is intentionally required but a missing UPC
        # does not remove the row; it is retained and marked for review.
        for field, label in (("sku", "SKU"), ("upc", "UPC"), ("description", "description")):
            if not str(item.get(field, "")).strip():
                errors.append(f"Missing {label}")

        if sku and sku_counts.get(sku, 0) > 1:
            errors.append("Duplicate SKU in purchase order")

        # Parse every numeric field without changing the raw values in item.
        numeric_fields = [
            ("retail", "RETAIL"), ("cost", "COST"), ("ext_cost", "EXT COST"),
            ("cartons", "CARTONS"), ("case_pack", "CASE PACK"),
            ("ext_qty", "EXT QTY"), ("cube", "CUBE"), ("kilograms", "KILOGRAMS"),
        ]
        parsed = {}
        for field, label in numeric_fields:
            # Commas are permitted only when they form valid thousands groups.
            raw_value = item.get(field)
            parsed[field] = to_decimal(raw_value, allow_commas=(field != "cost"))
            if raw_value in (None, ""):
                errors.append(f"Missing {label}")
            elif parsed[field] is None:
                errors.append(f"Invalid {label} value '{raw_value}' - raw value preserved")

        # Quantities and costs cannot be negative in this purchase-order context.
        for field, label in (("cartons", "CARTONS"), ("case_pack", "CASE PACK"),
                             ("ext_qty", "EXT QTY"), ("retail", "RETAIL"),
                             ("cost", "COST"), ("ext_cost", "EXT COST"),
                             ("cube", "CUBE"), ("kilograms", "KILOGRAMS")):
            if parsed[field] is not None and parsed[field] < 0:
                errors.append(f"Negative {label} value is not allowed")

        cartons = parsed["cartons"]
        case_pack = parsed["case_pack"]
        printed_qty = parsed["ext_qty"]
        cost = parsed["cost"]
        printed_ext_cost = parsed["ext_cost"]
        expected_qty = None
        expected_cost = None

        if cartons is None or case_pack is None:
            errors.append("CARTONS or CASE PACK is missing/invalid")
        else:
            calculated_qty = cartons * case_pack
            if calculated_qty != calculated_qty.to_integral_value():
                errors.append("Calculated EXT QTY is not a whole number")
            else:
                expected_qty = int(calculated_qty)
                if printed_qty is None:
                    errors.append("Printed EXT QTY is missing/invalid")
                elif calculated_qty != printed_qty:
                    errors.append(
                        f"EXT QTY mismatch: printed {item.get('ext_qty')}, expected {expected_qty}"
                    )

        if cost is None:
            # A malformed value such as 55,440 is deliberately not interpreted
            # as 55.440 or 55440. The original string stays untouched.
            if item.get("cost") not in (None, ""):
                if not any(error.startswith("Invalid COST") for error in errors):
                    errors.append(f"Invalid COST value '{item.get('cost')}' - raw value preserved")
            else:
                errors.append("COST is missing")
        elif expected_qty is not None:
            expected_cost = (cost * Decimal(expected_qty)).quantize(Decimal("0.001"))
            if printed_ext_cost is None:
                errors.append("Printed EXT COST is missing/invalid")
            elif expected_cost != printed_ext_cost:
                errors.append(
                    f"EXT COST mismatch: printed {item.get('ext_cost')}, expected {expected_cost:.3f}"
                )

        if printed_ext_cost is None:
            all_printed_costs_valid = False
        else:
            printed_cost_total += printed_ext_cost

        item["expected_ext_qty"] = expected_qty
        item["expected_ext_cost"] = f"{expected_cost:.3f}" if expected_cost is not None else None
        item["validation_errors"] = list(dict.fromkeys(errors))
        item["is_valid"] = not item["validation_errors"]

    # Header total is compared with the sum of printed line totals. A mismatch
    # is a PO-level warning, not a reason to rewrite any line-item values.
    total_cost = to_decimal(order["header"].get("total_cost"))
    if total_cost is not None and all_printed_costs_valid:
        if printed_cost_total == total_cost:
            order["po_total_check"] = "MATCH"
        else:
            order["po_total_check"] = (
                f"MISMATCH (printed lines {printed_cost_total:.3f}, header total {total_cost:.3f})"
            )
    else:
        order["po_total_check"] = "NOT CHECKED"

    return order
