"""
buyer_lookup.py
───────────────
Enrich extracted PO fields using the mapping.csv and price_region.csv
reference tables.  Fills in account numbers, party site numbers,
pricing region, and other fields that are NOT in the PO itself.
"""

from __future__ import annotations

import csv
import logging
from pathlib import Path
from typing import Any, Dict, List, Optional

import openpyxl

import yaml

log = logging.getLogger(__name__)


def _load_schema() -> Dict[str, Any]:
    """Load config/schema.yaml (columns definition).  Falls back to {} on error."""
    schema_path = Path(__file__).parent.parent / "config" / "schema.yaml"
    if schema_path.exists():
        with open(schema_path, encoding="utf-8") as f:
            return yaml.safe_load(f) or {}
    log.warning("schema.yaml not found at %s — using built-in fallback", schema_path)
    return {}


# ── Load reference tables ───────────────────────────────────────────────────

def load_mapping(csv_path: str | Path) -> List[Dict[str, str]]:
    """Load mapping.csv or mapping.xlsx into a list of row dicts."""
    path = Path(csv_path)
    rows: List[Dict[str, str]] = []
    if path.suffix.lower() == ".xlsx":
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        ws = wb.active
        headers = [str(cell.value).strip() if cell.value is not None else "" for cell in next(ws.iter_rows(min_row=1, max_row=1))]
        for row in ws.iter_rows(min_row=2, values_only=True):
            if all(v is None for v in row):
                continue
            rows.append({headers[i]: (str(v).strip() if v is not None else "") for i, v in enumerate(row)})
        wb.close()
    else:
        with open(path, newline="", encoding="utf-8-sig") as f:
            reader = csv.DictReader(f)
            for row in reader:
                rows.append({k.strip(): v.strip() for k, v in row.items()})
    log.info("Loaded %d mapping rows from %s", len(rows), path.name)
    return rows


def load_price_regions(csv_path: str | Path) -> Dict[str, str]:
    """Load price_region.csv into {country_name: region_code} dict."""
    regions: Dict[str, str] = {}
    with open(csv_path, newline="", encoding="utf-8-sig") as f:
        reader = csv.DictReader(f)
        for row in reader:
            country = row.get("Invoice to Country", "").strip()
            code = row.get("Pricing Region Mapping", "").strip()
            if country and code:
                regions[country.upper()] = code
    log.info("Loaded %d price region mappings", len(regions))
    return regions


# ── Matching helpers ────────────────────────────────────────────────────────
# Column list loaded from config/schema.yaml so non-coders can extend the
# mapping/unmapped CSV schema without touching Python code.
_FALLBACK_MAPPING_COLUMNS = [
    "Sold To (Customer Name)", "Business unit", "Address 1 (sold to)",
    "Ship to customer", "Ship to address1", "Ship to address2",
    "Ship to address number", "Bill to", "Bill to address",
    "Bill to number", "Customer Number", "Party Site", "pricing_region",
]
MAPPING_COLUMNS: List[str] = _load_schema().get("mapping_columns", _FALLBACK_MAPPING_COLUMNS)


UNMAPPED_LOG_COLUMNS = ["Sold To (Customer Name)", "Address", "PO Number"]


def record_unmapped(
    fields: Dict[str, str],
    entity: str,
    unmapped_path: Path,
    po_number: str = "",
) -> None:
    """
    Append one row to unmapped.csv (a simple manual-checker log).
    Columns: Sold To (Customer Name), Address, PO Number.
    No dedup — every encounter is logged so the checker can see frequency.
    """
    sold_to = (fields.get("_buyer_entity") or fields.get("Sold To (Customer Name)", "")).strip()
    address = (fields.get("Ship To Address") or fields.get("Bill To Address") or "").strip()

    unmapped_path.parent.mkdir(parents=True, exist_ok=True)
    write_header = not unmapped_path.exists() or unmapped_path.stat().st_size == 0
    with open(unmapped_path, "a", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=UNMAPPED_LOG_COLUMNS, delimiter="|")
        if write_header:
            writer.writeheader()
        writer.writerow({
            "Sold To (Customer Name)": sold_to,
            "Address": address,
            "PO Number": po_number,
        })
    log.info("Unmapped: logged '%s' PO=%s → %s", sold_to, po_number, unmapped_path)


def _fuzzy_match(needle: str, haystack: str) -> bool:
    """Case-insensitive substring match."""
    return needle.strip().upper() in haystack.strip().upper()


def find_mapping_row(
    mapping_rows: List[Dict[str, str]],
    sold_to_name: Optional[str] = None,
    business_unit: Optional[str] = None,
    buyer_entity: Optional[str] = None,
) -> Optional[Dict[str, str]]:
    """
    Find the best matching row from mapping.csv.
    Priority: sold_to_name + business_unit > sold_to_name > buyer_entity
    """
    candidates = mapping_rows

    # Try by sold-to name first
    if sold_to_name:
        name_matches = [
            r for r in candidates
            if _fuzzy_match(sold_to_name, r.get("Sold To (Customer Name)", ""))
            or _fuzzy_match(r.get("Sold To (Customer Name)", ""), sold_to_name)
        ]
        if name_matches:
            candidates = name_matches

    # Narrow by business unit
    if business_unit and len(candidates) > 1:
        bu_matches = [
            r for r in candidates
            if _fuzzy_match(business_unit, r.get("Business unit", ""))
        ]
        if bu_matches:
            candidates = bu_matches

    # Fallback: try buyer entity
    if not candidates or (len(candidates) == len(mapping_rows)):
        if buyer_entity:
            entity_matches = [
                r for r in mapping_rows
                if _fuzzy_match(buyer_entity, r.get("Sold To (Customer Name)", ""))
                or _fuzzy_match(r.get("Sold To (Customer Name)", ""), buyer_entity)
            ]
            if entity_matches:
                candidates = entity_matches

    if candidates:
        return candidates[0]
    return None


def resolve_pricing_region(
    price_regions: Dict[str, str],
    country: Optional[str] = None,
    ship_to_address: Optional[str] = None,
    bill_to_address: Optional[str] = None,
    named_place: Optional[str] = None,
) -> str:
    """
    Determine the pricing region code from a country name.
    Falls back to scanning the ship-to, bill-to, or named-place text for country keywords.
    """
    if country:
        norm = country.strip().upper()
        if norm in price_regions:
            return price_regions[norm]

    # Try to find a country name inside address/named-place text.
    # Named Place is scanned last since it may contain the clearest country info.
    for text in [bill_to_address, ship_to_address, named_place]:
        if not text:
            continue
        text_upper = text.upper()
        for country_name, code in price_regions.items():
            if country_name in text_upper:
                return code

    return ""


# ── Main enrichment function ────────────────────────────────────────────────

def enrich_fields(
    fields: Dict[str, str],
    mapping_rows: List[Dict[str, str]],
    price_regions: Dict[str, str],
    entity: str = "",
    unmapped_path: Optional[Path] = None,
    po_number: str = "",
) -> Dict[str, str]:
    """
    Enrich extracted header fields with lookup data.
    Mutates and returns *fields*.
    """
    # The buyer entity (Emerson entity that issued the PO) is the "Sold To"
    # for our system – these are intercompany POs.
    buyer_entity = fields.get("_buyer_entity", "")

    # Business unit: prefer value extracted from PDF, then fall back to
    # the detected entity type (ETS / PSS).  This is critical for entities
    # like "Emerson Saudi Arabia LLC" which appear in the mapping table
    # under both PSS and PWS with different party-site numbers.
    business_unit = fields.get("_business_unit") or entity

    # Find the matching mapping row using buyer entity + business unit
    mapping_row = find_mapping_row(
        mapping_rows,
        sold_to_name=buyer_entity or fields.get("Sold To (Customer Name)"),
        business_unit=business_unit,
        buyer_entity=buyer_entity,
    )

    if mapping_row:
        log.info(
            "Matched mapping row: %s / %s",
            mapping_row.get("Sold To (Customer Name)"),
            mapping_row.get("Business unit"),
        )

        # Sold To = the Emerson entity that placed the PO
        if buyer_entity:
            fields.setdefault("Sold To (Customer Name)", buyer_entity)
        if not fields.get("Sold To (Customer Name)"):
            fields["Sold To (Customer Name)"] = mapping_row.get(
                "Sold To (Customer Name)", ""
            )

        # Party Site No from mapping (column L)
        if "Party Site" in mapping_row and mapping_row["Party Site"]:
            fields.setdefault("Sold To (Party Site No)", mapping_row["Party Site"])
        else:
            log.warning("Sold To (Party Site No) not found in mapping for '%s'",
                        mapping_row.get("Sold To (Customer Name)", ""))

        # Ship To Account No. from mapping (column G - Ship to address number)
        if "Ship to address number" in mapping_row and mapping_row["Ship to address number"]:
            fields.setdefault("Ship To Account No.", mapping_row["Ship to address number"])
        else:
            log.warning("Ship To Account No. not found in mapping for '%s'",
                        mapping_row.get("Sold To (Customer Name)", ""))

        # Bill To Account No. from mapping (column J - Bill to number)
        if "Bill to number" in mapping_row and mapping_row["Bill to number"]:
            fields.setdefault("Bill To Account No.", mapping_row["Bill to number"])
        else:
            log.warning("Bill To Account No. not found in mapping for '%s'",
                        mapping_row.get("Sold To (Customer Name)", ""))

        # Ship-to address: mapping is authoritative (curated), override PDF extraction
        ship_parts = [
            mapping_row.get("Ship to customer", ""),
            mapping_row.get("Ship to address1", ""),
            mapping_row.get("Ship to address2", ""),
        ]
        ship_addr = ", ".join(p for p in ship_parts if p)
        if ship_addr:
            fields["Ship To Address"] = ship_addr

        # Bill-to address: mapping is authoritative (curated), override PDF extraction
        bill_parts = [
            mapping_row.get("Bill to", ""),
            mapping_row.get("Bill to address", ""),
        ]
        bill_addr = ", ".join(p for p in bill_parts if p)
        if bill_addr:
            fields["Bill To Address"] = bill_addr

        # Customer Number
        if "Customer Number" in mapping_row and mapping_row["Customer Number"]:
            fields.setdefault("_customer_number", mapping_row["Customer Number"])

        # Business unit (for downstream rules)
        if "Business unit" in mapping_row:
            fields.setdefault("_business_unit", mapping_row["Business unit"])

        # Explicit pricing_region from mapping (authoritative – used when
        # addresses contain no country name, e.g. Emerson FZE → AE)
        mapping_pr = mapping_row.get("pricing_region", "").strip()
        if mapping_pr:
            fields.setdefault("Pricing Region", mapping_pr)
    else:
        log.warning("No matching mapping row found")
        if unmapped_path:
            record_unmapped(fields, entity, unmapped_path, po_number=po_number)

    # Pricing region (address-based fallback when mapping has no explicit code)
    region = resolve_pricing_region(
        price_regions,
        ship_to_address=fields.get("Ship To Address"),
        bill_to_address=fields.get("Bill To Address"),
        named_place=fields.get("Named Place"),
    )
    if region:
        fields.setdefault("Pricing Region", region)

    return fields
