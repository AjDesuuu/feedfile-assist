"""
validate_output.py
──────────────────
Required-field checks and format validation before generating the feed file.
"""

from __future__ import annotations

import logging
import re
from dataclasses import dataclass, field
from typing import Dict, List

from .field_aliases import ENTITY_OUTPUT_COLUMNS, OUTPUT_COLUMNS

log = logging.getLogger(__name__)

# Fields that MUST be present for a valid feed row
REQUIRED_FIELDS = [
    "Order Type",
    "Purchase Order No.",
    "PO Date",
    "Sold To (Customer Name)",
    "Ship To Address",
    "Bill To Address",
    "Currency",
    "Payment Terms",
]

# Fields that should be numeric
NUMERIC_FIELDS = [
    "Sold To (Party Site No)",
    "Ship To Account No.",
    "Bill To Account No.",
    "End User (Party Site No)",
]

# Date pattern (DD-MMM-YYYY or DD/MM/YYYY or similar)
_DATE_RE = re.compile(
    r"^\d{1,2}[-/]\w{2,9}[-/]\d{2,4}$"
)


@dataclass
class ValidationResult:
    """Container for validation results."""
    is_valid: bool = True
    errors: List[str] = field(default_factory=list)
    warnings: List[str] = field(default_factory=list)


def validate_row(row: Dict[str, str], entity: str = "PSS") -> ValidationResult:
    """
    Validate a single output row (dict keyed by OUTPUT_COLUMNS).
    Returns a ``ValidationResult``.
    """
    result = ValidationResult()
    schema = ENTITY_OUTPUT_COLUMNS.get(entity, OUTPUT_COLUMNS)

    # 1. Required fields
    for fld in REQUIRED_FIELDS:
        val = row.get(fld, "").strip()
        if not val:
            result.errors.append(f"Missing required field: {fld}")
            result.is_valid = False

    # 2. Date format check
    for date_fld in ["PO Date", "Req. Delivery", "Req. Ship"]:
        val = row.get(date_fld, "").strip()
        if val and not _DATE_RE.match(val):
            result.warnings.append(
                f"Date field '{date_fld}' has unexpected format: {val}"
            )

    # 3. Numeric fields
    for fld in NUMERIC_FIELDS:
        val = row.get(fld, "").strip()
        if val and not val.replace(" ", "").isdigit():
            result.warnings.append(
                f"Field '{fld}' expected numeric but got: {val}"
            )

    # 4. PO number should be digits
    po = row.get("Purchase Order No.", "").strip()
    if po and not po.isdigit():
        result.warnings.append(f"PO number contains non-digits: {po}")

    # 5. Unknown columns (anything not in our schema)
    for key in row:
        if key not in schema and not key.startswith("_"):
            result.warnings.append(f"Extra field not in schema: {key}")

    if result.errors:
        log.warning("Validation FAILED: %s", "; ".join(result.errors))
    if result.warnings:
        log.info("Validation warnings: %s", "; ".join(result.warnings))

    return result


def validate_line_items(items: List[Dict[str, str]]) -> ValidationResult:
    """Validate the list of line items."""
    result = ValidationResult()
    if not items:
        result.warnings.append("No line items found")

    for i, item in enumerate(items):
        if not item.get("description") and not item.get("part_number"):
            result.warnings.append(f"Line item {i+1}: missing description/part number")
        if not item.get("qty"):
            result.warnings.append(f"Line item {i+1}: missing quantity")
        if not item.get("unit_price"):
            result.warnings.append(f"Line item {i+1}: missing unit price")

    return result
