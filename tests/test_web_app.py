"""Tests for the Flask web UI and serverless API endpoints."""

import base64
import io
import unittest
from pathlib import Path

import openpyxl

from api.index import app


class TestWebApp(unittest.TestCase):
    def setUp(self) -> None:
        self.client = app.test_client()
        self.root = Path(__file__).resolve().parent.parent

    def test_index_and_health(self) -> None:
        r_idx = self.client.get("/")
        self.assertEqual(r_idx.status_code, 200)
        self.assertIn(b"Product Catalogue Excel Updater", r_idx.data)

        r_hp = self.client.get("/api/health")
        self.assertEqual(r_hp.status_code, 200)
        self.assertEqual(r_hp.get_json()["status"], "ok")

    def test_sample_processing_and_xlsx_downloads(self) -> None:
        resp = self.client.post("/api/process", data={"use_sample": "true", "stock_mode": "pack"})
        self.assertEqual(resp.status_code, 200)
        payload = resp.get_json()

        self.assertEqual(payload["summary"]["matched_count"], 4)
        self.assertEqual(payload["summary"]["ambiguous_count"], 1)
        self.assertEqual(payload["summary"]["unmatched_count"], 4)

        prod_bytes = base64.b64decode(payload["files"]["updated_product_b64"])
        rep_bytes = base64.b64decode(payload["files"]["reconciliation_report_b64"])

        wb_prod = openpyxl.load_workbook(io.BytesIO(prod_bytes))
        ws_prod = wb_prod["Products"]
        self.assertEqual(ws_prod.cell(89, 7).value, 1035)
        self.assertEqual(ws_prod.cell(517, 5).value, 55)
        self.assertEqual(ws_prod.cell(517, 7).value, 8)
        wb_prod.close()

        wb_rep = openpyxl.load_workbook(io.BytesIO(rep_bytes))
        self.assertIn("Matched_Updates", wb_rep.sheetnames)
        self.assertIn("Ambiguous_Manual_Review", wb_rep.sheetnames)
        self.assertIn("Unmatched_Additional", wb_rep.sheetnames)
        wb_rep.close()

    def test_multipart_upload_and_validation_errors(self) -> None:
        # Missing files -> 400
        r_bad = self.client.post("/api/process", data={})
        self.assertEqual(r_bad.status_code, 400)

        # Valid multipart upload
        prod_bytes = (self.root / "input" / "Product Details XL.xls").read_bytes()
        farm_bytes = (self.root / "input" / "Farmer Extract XL.xls").read_bytes()

        r_ok = self.client.post(
            "/api/process",
            data={
                "product_file": (io.BytesIO(prod_bytes), "Product Details XL.xls"),
                "farmer_file": (io.BytesIO(farm_bytes), "Farmer Extract XL.xls"),
                "stock_mode": "pack",
            },
            content_type="multipart/form-data",
        )
        self.assertEqual(r_ok.status_code, 200)
        self.assertEqual(r_ok.get_json()["summary"]["matched_count"], 4)


if __name__ == "__main__":
    unittest.main()
