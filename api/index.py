"""Flask web application & Vercel Python serverless entry point for Product Excel Updater."""

from __future__ import annotations

import base64
import sys
from pathlib import Path

from flask import Flask, jsonify, render_template, request

ROOT_DIR = Path(__file__).resolve().parent.parent
if str(ROOT_DIR) not in sys.path:
    sys.path.insert(0, str(ROOT_DIR))

from src.config import MatchConfig
from src.updater import run_update_from_bytes

app = Flask(__name__, template_folder=str(ROOT_DIR / "templates"))
app.config["MAX_CONTENT_LENGTH"] = 25 * 1024 * 1024  # 25 MB max upload

SAMPLE_PRODUCT_PATH = ROOT_DIR / "input" / "Product Details XL.xls"
SAMPLE_FARMER_PATH = ROOT_DIR / "input" / "Farmer Extract XL.xls"


def _parse_match_config(form) -> MatchConfig:
    stock_mode = form.get("stock_mode", "pack")
    if stock_mode not in ("pack", "delivered"):
        stock_mode = "pack"
    try:
        auto_th = float(form.get("auto_threshold", 0.86))
    except (TypeError, ValueError):
        auto_th = 0.86
    try:
        rev_th = float(form.get("review_threshold", 0.62))
    except (TypeError, ValueError):
        rev_th = 0.62
    allow_not_used = str(form.get("allow_not_used", "")).lower() in ("1", "true", "on", "yes")
    return MatchConfig(
        auto_match_threshold=max(0.5, min(1.0, auto_th)),
        review_threshold=max(0.3, min(0.95, rev_th)),
        stock_mode=stock_mode,
        allow_not_used_auto_update=allow_not_used,
    )


@app.get("/")
def index():
    samples_available = SAMPLE_PRODUCT_PATH.exists() and SAMPLE_FARMER_PATH.exists()
    return render_template("index.html", samples_available=samples_available)


@app.get("/api/health")
def health():
    return jsonify({"status": "ok", "service": "product-excel-updater"})


@app.post("/api/process")
def process_excels():
    use_sample = str(request.form.get("use_sample", "")).lower() in ("1", "true", "yes")

    if use_sample:
        if not (SAMPLE_PRODUCT_PATH.exists() and SAMPLE_FARMER_PATH.exists()):
            return jsonify({"error": "Sample Excel files are not bundled in this environment."}), 404
        prod_bytes = SAMPLE_PRODUCT_PATH.read_bytes()
        farm_bytes = SAMPLE_FARMER_PATH.read_bytes()
        prod_name = SAMPLE_PRODUCT_PATH.name
        farm_name = SAMPLE_FARMER_PATH.name
    else:
        prod_file = request.files.get("product_file")
        farm_file = request.files.get("farmer_file")
        if not prod_file or not prod_file.filename:
            return jsonify({"error": "Please upload the Product Details Excel file."}), 400
        if not farm_file or not farm_file.filename:
            return jsonify({"error": "Please upload the Farmer Extract Excel file."}), 400
        prod_bytes = prod_file.read()
        farm_bytes = farm_file.read()
        prod_name = prod_file.filename
        farm_name = farm_file.filename

    cfg = _parse_match_config(request.form)

    try:
        _, updated_prod_bytes, report_bytes, audit_payload = run_update_from_bytes(
            product_bytes=prod_bytes,
            farmer_bytes=farm_bytes,
            product_label=prod_name,
            farmer_label=farm_name,
            match_cfg=cfg,
        )
    except (ValueError, KeyError, FileNotFoundError) as exc:
        return jsonify({"error": str(exc)}), 400
    except Exception as exc:  # pragma: no cover - defensive fallback
        return jsonify({"error": f"Failed to process workbooks: {exc}"}), 500

    audit_payload["files"] = {
        "updated_product_name": "Updated_Product_Details.xlsx",
        "updated_product_b64": base64.b64encode(updated_prod_bytes).decode("ascii"),
        "reconciliation_report_name": "Reconciliation_Report.xlsx",
        "reconciliation_report_b64": base64.b64encode(report_bytes).decode("ascii"),
    }
    return jsonify(audit_payload)


if __name__ == "__main__":
    app.run(host="127.0.0.1", port=5000, debug=False)
