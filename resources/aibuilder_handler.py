"""
aibuilder_handler.py  (ai_builder_func/resources)
──────────────────────────────────────────────────
Self-contained handler for the AI Builder HTTP route.

Accepts pre-extracted fields from Power Automate AI Builder instead of a
raw PDF.  Performs the mapping-lookup + CSV build steps and returns the
same output shape as the main process_po route.

This module has NO dependency on the root resources/ package — it can be
deployed as a standalone Azure Function without pdfplumber, python-dotenv,
or any other PDF-related library.

Expected request body keys
──────────────────────────
  filename                   str   required  e.g. "ETS_4209479159.pdf"
  entity                     str   optional  "ETS" | "PSS" (auto-detected)
  fields                     dict  required  AI Builder key→value pairs
  line_items                 list  optional  AI Builder table rows
  mapping_xlsx_base64        str   required  base64-encoded mapping.xlsx
  price_region_csv_base64    str   required  base64-encoded price_region.csv
  unmapped_csv_base64        str   optional  (accepted for API parity, not used)

Returns
───────
  (response_dict, http_status_code)
"""

from __future__ import annotations

import base64
import logging
import re
import tempfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import yaml

from .buyer_lookup import enrich_fields, load_mapping, load_price_regions, resolve_pricing_region
from .build_feedfile import (
    build_line_item_rows,
    build_main_row,
    write_line_items_csv,
    write_main_csv,
    write_xlsx,
)
from .validate_output import validate_line_items, validate_row

log = logging.getLogger("iorderentry.aibuilder")

# ── Inline helpers (no pipeline.py dependency) ───────────────────────────────

_CURRENCY_CODES = {
    "USD", "EUR", "GBP", "AED", "SAR", "INR", "SGD", "KRW",
    "NGN", "AUD", "CAD", "JPY", "CNY", "CHF", "SEK", "NOK",
}
_PR_ALIASES = {"UAE": "AE", "KSA": "SA", "ROK": "KR", "UK": "GB"}

_ENTITY_PATTERNS: Dict[str, re.Pattern] = {
    "ETS": re.compile(
        r"Emerson\s+(?:Asia\s+Pacific|Process\s+Management|Automation\s+Solutions)",
        re.IGNORECASE,
    ),
    "PSS": re.compile(
        r"Emerson\s+(?:Saudi|FZE|SRL|Process|Rosemount|Micro\s+Motion)",
        re.IGNORECASE,
    ),
}


def _detect_entity(filename: str) -> str:
    """Detect entity (ETS or PSS) from filename prefix. Defaults to PSS."""
    name_upper = filename.upper()
    if name_upper.startswith("ETS"):
        return "ETS"
    if name_upper.startswith("PSS"):
        return "PSS"
    return "PSS"


def _load_config(config_path: Path) -> Dict[str, Any]:
    with open(config_path, encoding="utf-8") as f:
        return yaml.safe_load(f)


def _normalise_pricing_region(value: str, price_regions: Dict[str, str]) -> str:
    v = value.strip()
    if not v:
        return v
    vu = v.upper()
    code = price_regions.get(vu)
    if code:
        return code
    if vu in _PR_ALIASES:
        return _PR_ALIASES[vu]
    if vu in _CURRENCY_CODES:
        return ""
    return v


# ── Main handler ─────────────────────────────────────────────────────────────

def handle_aibuilder_request(
    body: Dict[str, Any],
    config_root: Path,
) -> Tuple[Dict[str, Any], int]:
    """
    Process an AI Builder request.

    Parameters
    ----------
    body        Parsed JSON request body.
    config_root Path that contains config/config.yaml.

    Returns
    -------
    (response_dict, http_status_code)
    """
    # ── 1. Validate inputs ────────────────────────────────────────────────────
    filename         = (body.get("filename") or "").strip()
    fields_raw       = body.get("fields") or {}
    line_items_raw   = body.get("line_items") or []
    mapping_b64      = (body.get("mapping_xlsx_base64") or "").strip()
    price_region_b64 = (body.get("price_region_csv_base64") or "").strip()
    entity_override  = (body.get("entity") or "").strip().upper()

    if not filename:
        return _err("Missing required field: 'filename'.", 400)
    if not fields_raw or not isinstance(fields_raw, dict):
        return _err("'fields' must be a non-empty JSON object.", 400)
    if not mapping_b64:
        return _err("Missing required field: 'mapping_xlsx_base64'.", 400)
    if not price_region_b64:
        return _err("Missing required field: 'price_region_csv_base64'.", 400)

    # ── 2. Decode files ───────────────────────────────────────────────────────
    try:
        mapping_bytes      = base64.b64decode(mapping_b64)
        price_region_bytes = base64.b64decode(price_region_b64)
    except Exception as exc:
        return _err(f"Invalid base64 content: {exc}", 400)

    # ── 3. Load config ────────────────────────────────────────────────────────
    try:
        cfg = _load_config(config_root / "config" / "config.yaml")
    except Exception as exc:
        log.exception("Failed to load config.yaml")
        return _err(f"Config load error: {exc}", 500)

    # ── 4. Detect entity ──────────────────────────────────────────────────────
    entity            = entity_override if entity_override in ("ETS", "PSS") else _detect_entity(filename)
    entity_cfg        = cfg.get("entities", {}).get(entity, {})
    defaults          = entity_cfg.get("defaults", {})
    line_item_defaults = entity_cfg.get("line_item_defaults", {})
    force_defaults    = entity_cfg.get("force_defaults", [])

    log.info("process_po_aibuilder: file=%s  entity=%s", filename, entity)

    with tempfile.TemporaryDirectory() as _tmp:
        tmp = Path(_tmp)

        # Write mapping files to temp dir
        mapping_path      = tmp / "mapping.xlsx"
        price_region_path = tmp / "price_region.csv"
        unmapped_path     = tmp / "unmapped.csv"

        mapping_path.write_bytes(mapping_bytes)
        price_region_path.write_bytes(price_region_bytes)

        # ── 5. Load reference tables ──────────────────────────────────────────
        try:
            mapping_rows  = load_mapping(mapping_path)
            price_regions = load_price_regions(price_region_path)
        except Exception as exc:
            log.exception("Failed to load mapping files")
            return _err(f"Mapping load error: {exc}", 500)

        # ── 6. Normalise fields ───────────────────────────────────────────────
        fields: Dict[str, str] = {
            k: str(v).strip()
            for k, v in fields_raw.items()
            if v is not None
        }

        # Carry earliest delivery date so build_main_row can compute Req. Ship
        if line_items_raw:
            dates = [
                it.get("delivery_date", "")
                for it in line_items_raw
                if it.get("delivery_date")
            ]
            if dates:
                fields["_earliest_delivery"] = dates[0]

        # ── 7. Enrich fields ──────────────────────────────────────────────────
        po_number = fields.get("Purchase Order No.", Path(filename).stem)
        fields = enrich_fields(
            fields,
            mapping_rows,
            price_regions,
            entity=entity,
            unmapped_path=unmapped_path,
            po_number=po_number,
        )

        # ── 8. Normalise Pricing Region ───────────────────────────────────────
        re_resolved = resolve_pricing_region(
            price_regions,
            ship_to_address=fields.get("Ship To Address"),
            bill_to_address=fields.get("Bill To Address"),
            named_place=fields.get("Named Place"),
        )
        if re_resolved:
            fields["Pricing Region"] = re_resolved
        elif fields.get("Pricing Region"):
            fields["Pricing Region"] = _normalise_pricing_region(
                fields["Pricing Region"], price_regions
            )

        # ── 9. Build output rows ──────────────────────────────────────────────
        ship_offset = cfg.get("delivery_ship_offset_days", 7)
        main_row = build_main_row(
            fields, defaults, ship_offset, entity=entity, force_defaults=force_defaults
        )

        # Final Pricing Region attempt using populated main_row addresses
        if not main_row.get("Pricing Region"):
            final_pr = resolve_pricing_region(
                price_regions,
                ship_to_address=main_row.get("Ship To Address"),
                bill_to_address=main_row.get("Bill To Address"),
                named_place=main_row.get("Named Place"),
            )
            if final_pr:
                main_row["Pricing Region"] = final_pr
                fields["Pricing Region"]   = final_pr

        li_rows = build_line_item_rows(
            line_items_raw, entity=entity, line_item_defaults=line_item_defaults
        )

        # ── 10. Validate ──────────────────────────────────────────────────────
        v_main  = validate_row(main_row, entity=entity)
        v_items = validate_line_items(li_rows)
        for e in v_main.errors:
            log.warning("Validation error: %s", e)
        for w in (v_main.warnings + v_items.warnings):
            log.info("Validation warning: %s", w)

        # ── 11. Write output files ────────────────────────────────────────────
        out_dir = tmp / "output" / entity
        stem    = Path(filename).stem

        write_main_csv(main_row, out_dir / f"{stem}_main.csv", entity=entity)
        write_line_items_csv(li_rows, out_dir / f"{stem}_line_items.csv", entity=entity)
        write_xlsx(main_row, li_rows, out_dir / f"{stem}.xlsx", entity=entity)

        # ── 12. Collect outputs ───────────────────────────────────────────────
        outputs: List[Dict[str, str]] = []
        for f in sorted(out_dir.rglob("*")):
            if f.is_file():
                outputs.append({
                    "filename":       f.name,
                    "content_base64": base64.b64encode(f.read_bytes()).decode(),
                })

        has_unmapped = unmapped_path.exists() and unmapped_path.stat().st_size > 0
        if has_unmapped:
            outputs.append({
                "filename":       "unmapped.csv",
                "content_base64": base64.b64encode(unmapped_path.read_bytes()).decode(),
            })

    log.info(
        "process_po_aibuilder: %d output file(s) for %s (has_unmapped=%s)",
        len(outputs), filename, has_unmapped,
    )

    return {
        "status":       "ok",
        "filename":     filename,
        "entity":       entity,
        "has_unmapped": has_unmapped,
        "outputs":      outputs,
    }, 200


def _err(message: str, status_code: int) -> Tuple[Dict[str, Any], int]:
    log.warning("process_po_aibuilder: %s (HTTP %d)", message, status_code)
    return {"status": "error", "message": message}, status_code
