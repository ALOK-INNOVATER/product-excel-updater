"""End-to-end integration tests for Excel loading, updating, edge cases, and report generation."""

import io
import tempfile
import unittest
from pathlib import Path

import openpyxl

from src.config import MatchConfig
from src.io_utils import load_workbook_resilient
from src.updater import run_update


class TestUpdaterEndToEnd(unittest.TestCase):
    def test_real_dataset_update_and_field_preservation(self) -> None:
        base_dir = Path(__file__).resolve().parent.parent
        prod_file = base_dir / "input" / "Product Details XL.xls"
        farmer_file = base_dir / "input" / "Farmer Extract XL.xls"

        with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as tmp:
            tmp_path = Path(tmp)
            out_prod = tmp_path / "Updated_Product_Details.xlsx"
            out_rep = tmp_path / "Reconciliation_Report.xlsx"
            out_json = tmp_path / "audit.json"

            res = run_update(
                product_file=prod_file,
                farmer_file=farmer_file,
                output_product_path=out_prod,
                output_report_path=out_rep,
                output_json_path=out_json,
                match_cfg=MatchConfig(),
            )

            self.assertEqual(res.total_farmer_rows, 9)
            self.assertEqual(len(res.matched_updates), 4)
            self.assertEqual(len(res.ambiguous_outcomes), 1)
            self.assertEqual(len(res.unmatched_outcomes), 4)
            self.assertTrue(out_prod.exists())
            self.assertTrue(out_rep.exists())
            self.assertTrue(out_json.exists())

            wb_orig = load_workbook_resilient(prod_file, data_only=False)
            wb_upd = openpyxl.load_workbook(io.BytesIO(out_prod.read_bytes()), data_only=False)
            try:
                ws_orig = wb_orig["Products"]
                ws_upd = wb_upd["Products"]

                self.assertEqual(ws_upd.max_row, ws_orig.max_row)
                self.assertEqual(ws_upd.max_column, ws_orig.max_column)

                expected_updates = {
                    (89, 5): 29,
                    (89, 6): 30,
                    (89, 7): 1035,
                    (517, 5): 55,
                    (517, 6): 55,
                    (517, 7): 8,
                    (527, 5): 21,
                    (527, 6): 25,
                    (527, 7): 5,
                    (522, 5): 55,
                    (522, 6): 55,
                    (522, 7): 8,
                }

                # Verify exact updates AND 100% preservation of all other cells across all rows & columns
                for r in range(1, ws_orig.max_row + 1):
                    for c in range(1, ws_orig.max_column + 1):
                        if (r, c) in expected_updates:
                            self.assertEqual(ws_upd.cell(r, c).value, expected_updates[(r, c)])
                        else:
                            self.assertEqual(
                                ws_upd.cell(r, c).value,
                                ws_orig.cell(r, c).value,
                                f"Unexpected modification at ({r}, {c})",
                            )
            finally:
                wb_orig.close()
                wb_upd.close()

    def test_synthetic_missing_values_uncached_formula_and_duplicate_deliveries(self) -> None:
        with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as tmp:
            tmp_path = Path(tmp)
            prod_path = tmp_path / "prod.xlsx"
            farm_path = tmp_path / "farm.xlsx"
            out_prod = tmp_path / "out_prod.xlsx"

            wb_p = openpyxl.Workbook()
            ws_p = wb_p.active
            ws_p.title = "Products"
            ws_p.append([
                "product_id", "parent_product_name", "child_product_name", "item_code",
                "price", "mrp_price", "stock", "quantity", "unit", "type",
                "Category", "Sub-category", "Brand", "Status",
            ])
            ws_p.append([
                "101", "Palak / Spinach - Natural", "-", "ITEM101",
                25, 30, 10, 1, "Bundle", "simple_product",
                "Veggies & Fruits", "Leafy Vegetables", "Sudh Desi", "Enabled",
            ])
            wb_p.save(prod_path)
            wb_p.close()

            wb_f = openpyxl.Workbook()
            ws_f = wb_f.active
            ws_f.append([
                "Product name", "Product Category", "Ordered Quantity", "Delivered Qnty",
                "Unit", "Cost Price", "Pack Size", "Count of Pack", "Sale Price", "MRP",
            ])
            ws_f.append(["Spinach", "Leafy Vegetables", 5, 5, "Bundle", 20, 1, "=D2/G2", "₹32", None])
            ws_f.append(["Palak", "Leafy Vegetables", 3, 3, "Bundle", 20, 1, "=D3/G3", None, 35])
            wb_f.save(farm_path)
            wb_f.close()

            res = run_update(
                product_file=prod_path,
                farmer_file=farm_path,
                output_product_path=out_prod,
                match_cfg=MatchConfig(),
            )
            self.assertEqual(len(res.matched_updates), 2)

            wb_out = openpyxl.load_workbook(io.BytesIO(out_prod.read_bytes()))
            try:
                ws_out = wb_out["Products"]
                self.assertEqual(ws_out.cell(2, 5).value, 32)
                self.assertEqual(ws_out.cell(2, 6).value, 35)
                self.assertEqual(ws_out.cell(2, 7).value, 18)
                self.assertEqual(ws_out.cell(2, 4).value, "ITEM101")
                self.assertEqual(ws_out.cell(2, 13).value, "Sudh Desi")
            finally:
                wb_out.close()


if __name__ == "__main__":
    unittest.main()
