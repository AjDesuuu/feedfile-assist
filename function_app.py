"""
ai_builder_func/function_app.py
────────────────────────────────
Standalone Azure Functions app for the AI Builder integration.

This is a lightweight deployment that does NOT require pdfplumber.
Power Automate extracts the PDF fields via AI Builder, then POSTs the
structured data here to perform the mapping-lookup and CSV generation.

Deploy this function separately from the full PDF-processing function when
you want a smaller, faster package that skips PDF parsing entirely.

Request body (JSON)
───────────────────
  filename                  str   required  e.g. "ETS_4209479159.pdf"
  entity                    str   optional  "ETS" | "PSS" (auto-detected from filename)
  fields                    dict  required  AI Builder extracted header fields
    {
      "Purchase Order No.": "4209479159",
      "PO Date":            "14-APR-2026",
      "Sold To Name":       "Emerson ...",
      "Ship To Address":    "...",
      "Bill To Address":    "...",
      ...
    }
  line_items                list  optional  AI Builder extracted table rows
    [
      {
        "part_number":   "12345",
        "description":   "Widget",
        "quantity":      "2",
        "unit_price":    "100.00",
        "delivery_date": "14-APR-2026"
      },
      ...
    ]
  mapping_xlsx_base64       str   required  base64-encoded mapping.xlsx
  price_region_csv_base64   str   required  base64-encoded price_region.csv
  unmapped_csv_base64       str   optional  base64-encoded current unmapped.csv

Response body (JSON)
────────────────────
  {
    "status":       "ok",
    "filename":     "ETS_4209479159.pdf",
    "entity":       "ETS",
    "has_unmapped": false,
    "outputs": [
      { "filename": "ETS_4209479159_main.csv",       "content_base64": "..." },
      { "filename": "ETS_4209479159_line_items.csv", "content_base64": "..." },
      { "filename": "ETS_4209479159.xlsx",           "content_base64": "..." }
    ]
  }

Power Automate flow
───────────────────
  1. Trigger:   SharePoint file upload
  2. AI Builder: Extract fields from PDF
  3. Get file:  mapping.xlsx  from SharePoint /mappings/
  4. Get file:  price_region.csv from SharePoint /mappings/
  5. HTTP POST → this function
  6. Parse JSON response
  7. Save outputs to SharePoint or send email
"""

from __future__ import annotations

import json
import logging
from pathlib import Path

import azure.functions as func

from resources.aibuilder_handler import handle_aibuilder_request

# config/ lives next to function_app.py in the deployed zip.
# When running locally from the ai_builder_func/ subfolder it falls back to
# the workspace root (one level up) where config/ also exists.
_HERE = Path(__file__).parent
PROJECT_ROOT = _HERE if (_HERE / "config").exists() else _HERE.parent

app = func.FunctionApp(http_auth_level=func.AuthLevel.FUNCTION)


@app.route(route="process_po_aibuilder", methods=["POST"])
def process_po_aibuilder_http(req: func.HttpRequest) -> func.HttpResponse:
    logging.info("process_po_aibuilder: request received")

    try:
        body = req.get_json()
    except ValueError:
        return func.HttpResponse(
            json.dumps({"status": "error", "message": "Request body must be valid JSON."}),
            status_code=400,
            mimetype="application/json",
        )

    response_dict, status_code = handle_aibuilder_request(body, PROJECT_ROOT)

    return func.HttpResponse(
        json.dumps(response_dict),
        status_code=status_code,
        mimetype="application/json",
    )
