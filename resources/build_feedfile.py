"""
build_feedfile.py
─────────────────
Assemble extracted + enriched fields into the final standardised CSV
output, applying defaults and computing derived fields.
"""

from __future__ import annotations

import csv
import logging
from datetime import datetime, timedelta
from pathlib import Path
from typing import Any, Dict, List, Optional

import openpyxl
from openpyxl.styles import Font, PatternFill

from .field_aliases import (
    ENTITY_LINE_ITEM_COLUMNS,
    ENTITY_OUTPUT_COLUMNS,
    LINE_ITEM_COLUMNS,
    OUTPUT_COLUMNS,
)

log = logging.getLogger(__name__)


# ── Date helpers ─────────────────────────────────────────────────────────────

_DATE_FORMATS = [
    "%d-%b-%Y",   # 14-APR-2026
    "%d-%m-%Y",   # 14-04-2026
    "%d/%m/%Y",   # 14/04/2026
    "%m/%d/%Y",   # 04/14/2026
    "%Y-%m-%d",   # 2026-04-14
    "%d-%B-%Y",   # 14-April-2026
    "%m-%d-%Y",   # 06-01-2026  (US month-day-year)
]


def _parse_date(date_str: str) -> Optional[datetime]:
    """Try multiple date formats."""
    if not date_str:
        return None
    clean = date_str.strip()
    for fmt in _DATE_FORMATS:
        try:
            return datetime.strptime(clean, fmt)
        except ValueError:
            continue
    log.warning("Could not parse date: %s", date_str)
    return None


def _format_date(dt: Optional[datetime]) -> str:
    if dt is None:
        return ""
    return dt.strftime("%d-%b-%Y").upper()


# ── Build one main row ──────────────────────────────────────────────────────

def build_main_row(
    fields: Dict[str, str],
    defaults: Dict[str, Any],
    ship_offset_days: int = 7,
    entity: str = "PSS",
    force_defaults: Optional[List[str]] = None,
) -> Dict[str, str]:
    """
    Build a single output row from extracted + enriched fields,
    filling in defaults and computing derived values.

    force_defaults: list of config key names whose default values always
    override any extracted value (e.g. ["end_user_party_site"]).
    """
    _forced: set = set(force_defaults or [])

    def _val(field_key: str, config_key: str, fallback: str = "") -> str:
        """Return default if config_key is forced, else extracted value with default fallback."""
        if config_key in _forced:
            return defaults.get(config_key, fallback)
        return fields.get(field_key, defaults.get(config_key, fallback))
    row: Dict[str, str] = {}

    # ── Directly mapped fields ──
    row["Order Type"] = defaults.get("order_type", "Standard_SDC")
    row["Purchase Order No."] = fields.get("Purchase Order No.", "")

    # Normalise PO Date to DD-MMM-YYYY
    raw_date = fields.get("PO Date", "")
    parsed_dt = _parse_date(raw_date)
    row["PO Date"] = _format_date(parsed_dt) if parsed_dt else raw_date
    row["PO Received"] = row["PO Date"]

    # For ETS, the Sold To is the Emerson entity on the PO header (e.g. "Emerson Korea Ltd.")
    # For PSS and others, use the "Sold To:" label value from the tables.
    if entity == "ETS":
        row["Sold To (Customer Name)"] = fields.get(
            "_buyer_entity", fields.get("Sold To (Customer Name)", "")
        )
    else:
        row["Sold To (Customer Name)"] = fields.get("Sold To (Customer Name)", "")
    row["Sold To (Party Site No)"] = fields.get("Sold To (Party Site No)", "")

    row["Ship To Address"] = fields.get("Ship To Address", "") or "TO BE DETERMINED"

    
    
    row["Ship To Account No."] = fields.get("Ship To Account No.", "") or "497958"

    row["Bill To Address"] = fields.get("Bill To Address", "")
    row["Bill To Account No."] = fields.get("Bill To Account No.", "")

    row["Admin"] = fields.get("Admin", defaults.get("admin", ""))

    # Delivery date: from line items (earliest) or PO header
    req_delivery = fields.get("_earliest_delivery", "")
    if req_delivery:
        dt = _parse_date(req_delivery)
        row["Req. Delivery"] = _format_date(dt) if dt else req_delivery
    else:
        row["Req. Delivery"] = ""

    # Req. Ship = Req. Delivery minus offset
    if req_delivery:
        dt = _parse_date(req_delivery)
        if dt:
            ship_dt = dt - timedelta(days=ship_offset_days)
            row["Req. Ship"] = _format_date(ship_dt)
        else:
            row["Req. Ship"] = ""
    else:
        row["Req. Ship"] = ""

    row["Currency"] = fields.get("Currency", defaults.get("currency", "USD"))

    # End user
    row["End User (Customer Name)"] = _val(
        "End User (Customer Name)", "end_user_name"
    )
    row["End User (Party Site No)"] = _val(
        "End User (Party Site No)", "end_user_party_site",
    ) or fields.get("_end_user_id", "")

    row["End Use"] = _val("End Use", "end_use", "other")

    # Shipping
    row["Shipping Terms"] = _val("Shipping Terms", "shipping_terms")
    row["Named Place"] = _val("Named Place", "named_place")
    row["Inland Carrier Frt Terms"] = fields.get(
        "Inland Carrier Frt Terms",
        defaults.get("inland_carrier_frt_terms", ""),
    )
    row["Inland Carrier Collect Acct"] = fields.get(
        "Inland Carrier Collect Acct",
        defaults.get("inland_carrier_collect_acct", ""),
    )
    row["Shipping Instructions"] = fields.get(
        "Shipping Instructions",
        defaults.get("shipping_instructions", ""),
    )

    row["Payment Terms"] = defaults.get("payment_terms", "NET30")
    row["Checkpoint Party Type"] = defaults.get(
        "checkpoint_party_type", "Intercompany Order"
    )
    row["Pricing Region"] = _val("Pricing Region", "pricing_region")

    # ── Entity-specific fields ──
    if entity == "ETS":
        row["Kind of Business"] = fields.get(
            "Kind of Business", defaults.get("kind_of_business", "")
        )
        row["Order Tier"] = fields.get(
            "Order Tier", defaults.get("order_tier", "")
        )
        row["Rep contact"] = fields.get("Rep contact", "")
    else:
        # PSS has End-use (separate from End Use)
        row["End-use"] = fields.get(
            "End-use", defaults.get("end_use_detail", "Internal")
        )

    row["Rep Order No"] = "" if entity == "ETS" else fields.get("Rep Order No", "")
    row["Cust Proj Name/No"] = fields.get("Cust Proj Name/No", "")
    row["Internal Proj Name/No"] = fields.get(
        "Internal Proj Name/No",
        defaults.get("internal_proj_name_no", ""),
    )
    row["System ID"] = fields.get("System ID", defaults.get("system_id", ""))
    row["Additional Email Address"] = fields.get("Additional Email Address", "")

    return row


# ── Build line-item rows ────────────────────────────────────────────────────

def build_line_item_rows(
    items: List[Dict[str, str]],
    entity: str = "PSS",
    line_item_defaults: Optional[Dict[str, Any]] = None,
) -> List[Dict[str, str]]:
    """Convert raw line items to the entity-specific line_items schema."""
    rows = []
    li_defaults = line_item_defaults or {}

    for i, item in enumerate(items, start=1):
        if entity == "ETS":
            # ETS: Line Number, Model Name, Model String, Quantity,
            #      Warehouse, Manual Modifier Name, Price Adjustment
            part = item.get("part_number", item.get("description", ""))
            # Model String is ONLY used for slash-separated configurable items
            # (e.g. "DL8/8000A2/..."). Model Name = segment before the first "/".
            # For all other items (flat parts, hyphen-coded models, etc.)
            # Model Name = full string, Model String = empty.
            if "/" in part:
                model_name = part.split("/")[0]
                model_string = part
            else:
                model_name = part
                model_string = ""
            row = {
                "Line Number": str(i),
                "Model Name": model_name,
                "Model String": model_string,
                "Quantity": item.get("qty", ""),
                "Warehouse": li_defaults.get("warehouse", "RAF"),
                "Manual Modifier Name": li_defaults.get(
                    "manual_modifier_name", "Manual Price Adjustment|NEWPRICE"
                ),
                "Price Adjustment": item.get("unit_price", ""),
            }
        else:
            # PSS: Order Line, Ordered Items, Qty, Unit Selling Price
            row = {
                "Order Line": str(i),
                "Ordered Items": item.get("description", item.get("part_number", "")),
                "Qty": item.get("qty", ""),
                "Unit Selling Price": item.get("unit_price", ""),
            }
        rows.append(row)
    return rows


# ── Write CSV ───────────────────────────────────────────────────────────────

def write_main_csv(
    row: Dict[str, str],
    output_path: str | Path,
    entity: str = "PSS",
) -> Path:
    """Write the main header CSV."""
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    columns = ENTITY_OUTPUT_COLUMNS.get(entity, OUTPUT_COLUMNS)
    with open(output_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=columns)
        writer.writeheader()
        # Only write columns that are in the schema
        filtered = {k: v for k, v in row.items() if k in columns}
        writer.writerow(filtered)

    log.info("Wrote main CSV: %s", output_path)
    return output_path


def write_line_items_csv(
    items: List[Dict[str, str]],
    output_path: str | Path,
    entity: str = "PSS",
) -> Path:
    """Write the line-items CSV."""
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    columns = ENTITY_LINE_ITEM_COLUMNS.get(entity, LINE_ITEM_COLUMNS)
    with open(output_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=columns)
        writer.writeheader()
        for item in items:
            filtered = {k: v for k, v in item.items() if k in columns}
            writer.writerow(filtered)

    log.info("Wrote line items CSV: %s (%d items)", output_path, len(items))
    return output_path


def write_xlsx(
    main_row: Dict[str, str],
    line_items: List[Dict[str, str]],
    output_path: str | Path,
    entity: str = "PSS",
) -> Path:
    """Write main + line items into a single .xlsx with two tabs."""
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    main_columns = ENTITY_OUTPUT_COLUMNS.get(entity, OUTPUT_COLUMNS)
    li_columns = ENTITY_LINE_ITEM_COLUMNS.get(entity, LINE_ITEM_COLUMNS)

    wb = openpyxl.Workbook()

    # ── Tab 1: Main ──
    ws_main = wb.active
    ws_main.title = "Main"
    _write_sheet(ws_main, main_columns, [main_row])

    # ── Tab 2: Line Items ──
    ws_li = wb.create_sheet(title="Line Items")
    _write_sheet(ws_li, li_columns, line_items)

    try:
        wb.save(output_path)
    except PermissionError:
        log.warning(
            "Cannot write XLSX (file may be open in Excel): %s", output_path
        )
        return output_path
    log.info("Wrote XLSX: %s", output_path)
    return output_path


def _write_sheet(
    ws,
    columns: List[str],
    rows: List[Dict[str, str]],
) -> None:
    """Write a header row + data rows to a worksheet."""
    header_font = Font(bold=True)
    header_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")

    ws.append(columns)
    for cell in ws[1]:
        cell.font = header_font
        cell.fill = header_fill

    for row in rows:
        ws.append([row.get(col, "") for col in columns])

    # Auto-fit column widths (approximate)
    for col_cells in ws.columns:
        max_len = max((len(str(c.value or "")) for c in col_cells), default=0)
        ws.column_dimensions[col_cells[0].column_letter].width = min(max_len + 2, 60)
