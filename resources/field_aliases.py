"""
field_aliases.py
────────────────
Canonical field names and all known label variations found across
different PO layouts.  Used by extract_header to map whatever text
appears in the document to ONE standard key.
"""

from __future__ import annotations

# ── Output schema (the target columns) ──────────────────────────────────────

# ETS main columns (33 columns)
ETS_OUTPUT_COLUMNS = [
    "Order Type",
    "Purchase Order No.",
    "PO Date",
    "PO Received",
    "Sold To (Customer Name)",
    "Sold To (Party Site No)",
    "Ship To Address",
    "Ship To Account No.",
    "Bill To Address",
    "Bill To Account No.",
    "Admin",
    "Req. Delivery",
    "Req. Ship",
    "Currency",
    "End User (Customer Name)",
    "End User (Party Site No)",
    "End Use",
    "Shipping Terms",
    "Named Place",
    "Inland Carrier Frt Terms",
    "Inland Carrier Collect Acct",
    "Shipping Instructions",
    "Payment Terms",
    "Checkpoint Party Type",
    "Kind of Business",
    "Pricing Region",
    "Order Tier",
    "Rep Order No",
    "Rep contact",
    "Cust Proj Name/No",
    "Internal Proj Name/No",
    "System ID",
    "Additional Email Address",
]

# PSS main columns (31 columns)
PSS_OUTPUT_COLUMNS = [
    "Order Type",
    "Purchase Order No.",
    "PO Date",
    "PO Received",
    "Sold To (Customer Name)",
    "Sold To (Party Site No)",
    "Ship To Address",
    "Ship To Account No.",
    "Bill To Address",
    "Bill To Account No.",
    "Admin",
    "Req. Delivery",
    "Req. Ship",
    "Currency",
    "End User (Customer Name)",
    "End User (Party Site No)",
    "End Use",
    "Shipping Terms",
    "Named Place",
    "Inland Carrier Frt Terms",
    "Inland Carrier Collect Acct",
    "Shipping Instructions",
    "Payment Terms",
    "Checkpoint Party Type",
    "Pricing Region",
    "End-use",
    "Rep Order No",
    "Cust Proj Name/No",
    "Internal Proj Name/No",
    "System ID",
    "Additional Email Address",
]

# Default (fallback) – same as PSS
OUTPUT_COLUMNS = PSS_OUTPUT_COLUMNS

# Entity → columns lookup
ENTITY_OUTPUT_COLUMNS = {
    "ETS": ETS_OUTPUT_COLUMNS,
    "PSS": PSS_OUTPUT_COLUMNS,
}

# ── Line-item columns ──────────────────────────────────────────────────────

# ETS line-item columns (7 columns)
ETS_LINE_ITEM_COLUMNS = [
    "Line Number",
    "Model Name",
    "Model String",
    "Quantity",
    "Warehouse",
    "Manual Modifier Name",
    "Price Adjustment",
]

# PSS line-item columns (4 columns)
PSS_LINE_ITEM_COLUMNS = [
    "Order Line",
    "Ordered Items",
    "Qty",
    "Unit Selling Price",
]

# Default (fallback) – same as PSS
LINE_ITEM_COLUMNS = PSS_LINE_ITEM_COLUMNS

# Entity → line-item columns lookup
ENTITY_LINE_ITEM_COLUMNS = {
    "ETS": ETS_LINE_ITEM_COLUMNS,
    "PSS": PSS_LINE_ITEM_COLUMNS,
}

# ── Alias mapping ───────────────────────────────────────────────────────────
# Keys   = canonical field name  (must match OUTPUT_COLUMNS)
# Values = list of lowercase label strings that map to that field.
#
# The parser will normalise extracted labels to lowercase before matching.

FIELD_ALIASES: dict[str, list[str]] = {
    "Purchase Order No.": [
        "purchase order number",
        "purchase order no",
        "purchase order no.",
        "order number",
        "order no",
        "order no.",
        "po number",
        "po no",
        "po no.",
        "po#",
        "epm po date po number",
    ],
    "PO Date": [
        "order date",
        "po date",
        "purchase order date",
    ],
    "Currency": [
        "currency",
    ],
    "Payment Terms": [
        "payment terms",
        "payment term",
        "terms of payment",
    ],
    "Shipping Terms": [
        "delivery terms",
        "shipping terms",
        "incoterms",
    ],
    "Named Place": [
        "final destination",
        "named place",
        "destination",
    ],
    "Ship To Address": [
        "ship to address",
        "ship to",
        "shipping address",
        "deliver to",
    ],
    "Bill To Address": [
        "bill to address",
        "bill to",
        "billing address",
        "invoice to",
        "mail invoice to",
    ],
    "Sold To (Customer Name)": [
        "sold to",
        "sold to:",
        "customer",
    ],
    "End User (Customer Name)": [
        "end user",
        "end user:",
        "end-user",
    ],
    "End User (Party Site No)": [
        "end user party site",
    ],
    "End Use": [
        "end use",
        "end use:",
        "end-use",
    ],
    "Additional Email Address": [
        "buyer email",
        "buyer e-mail",
        "contact email",
    ],
    "Ship Via": [
        "ship via",
    ],
    "Inland Carrier Frt Terms": [
        "inland carrier frt terms",
        "freight terms",
        "inland",
        "freight forwarder",
    ],
    "Cust Proj Name/No": [
        "project name",
        "project number",
        "project name :",
        "project number :",
        "cust proj",
    ],
    "Rep Order No": [
        "customer reference",
        "customer po",
        "rep order",
    ],
}


def build_reverse_lookup() -> dict[str, str]:
    """Return a dict mapping every lowercase alias → canonical field name."""
    lookup: dict[str, str] = {}
    for canonical, aliases in FIELD_ALIASES.items():
        for alias in aliases:
            lookup[alias.strip().lower()] = canonical
    return lookup


# Pre-built for quick access
ALIAS_LOOKUP = build_reverse_lookup()
