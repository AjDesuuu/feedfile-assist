"""
build_zip.py
─────────────
Build the deployment zip for the AI Builder function.

Run from anywhere inside the repo:
    python build_zip.py

Or from the repo root:
    python build_zip.py

Layout inside deploy_aibuilder.zip
───────────────────────────────────
  function_app.py
  host.json
  requirements.txt
  resources/__init__.py
  resources/aibuilder_handler.py
  resources/buyer_lookup.py
  resources/build_feedfile.py
  resources/field_aliases.py
  resources/validate_output.py
  config/config.yaml
  config/schema.yaml
"""

import pathlib
import zipfile

_THIS_DIR = pathlib.Path(__file__).parent          # .../ai_builder_func
_OUT_ZIP = _THIS_DIR / "deploy_aibuilder.zip"

entries = [
    # Azure Functions entry points
    (_THIS_DIR / "function_app.py",  "function_app.py"),
    (_THIS_DIR / "host.json",        "host.json"),
    (_THIS_DIR / "requirements.txt", "requirements.txt"),

    # Self-contained resource modules
    (_THIS_DIR / "resources/__init__.py",          "resources/__init__.py"),
    (_THIS_DIR / "resources/aibuilder_handler.py", "resources/aibuilder_handler.py"),
    (_THIS_DIR / "resources/buyer_lookup.py",      "resources/buyer_lookup.py"),
    (_THIS_DIR / "resources/build_feedfile.py",    "resources/build_feedfile.py"),
    (_THIS_DIR / "resources/field_aliases.py",     "resources/field_aliases.py"),
    (_THIS_DIR / "resources/validate_output.py",   "resources/validate_output.py"),

    # Config files (local copy — no parent folder dependency)
    (_THIS_DIR / "config/config.yaml",  "config/config.yaml"),
    (_THIS_DIR / "config/schema.yaml",  "config/schema.yaml"),
]

with zipfile.ZipFile(_OUT_ZIP, "w", zipfile.ZIP_DEFLATED) as zf:
    for src, arc in entries:
        if not src.exists():
            print(f"  MISSING  {src}")
            continue
        zf.write(src, arc)
        print(f"  +  {arc}")

print(f"\nDone. {_OUT_ZIP.name} ready at {_OUT_ZIP}")
