import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

from check_amazon_bom import audit_packing_list


class TestCheckAmazonBOM(unittest.TestCase):
    def test_all_ten_issue_codes(self) -> None:
        sample = (
            "sku,model_code,qty,qty_unit,unit_price,line_total,net_weight_kg,gross_weight_kg,weight_unit,hs_code,country_of_origin\n"
            "DE-100,,10,pcs,4.50,45.00,2.0,2.5,kg,85044095,CN\n"
            "DE-101,M-11,5,ctn,12.00,61.00,3.2,2.8,g,8504,CN\n"
            "DE-102,M-12,3,pcs,10.00,30.00,1.0,1.4,kg,85044095,\n"
            "DE-102B,M-12B,2,pcs,USD10.00,20.00,1.0,1.5,kg,85044095,CN\n"
            "DE-103,M-13,2,pcs,10.00,20.00,1.0,1.5,,85044095,CN\n"
            "DE-104,M-14,2,pcs,10.00,20.00,1.0,1.5,kg,85044095,CN,EXTRA\n"
        )
        with tempfile.TemporaryDirectory() as tmp:
            csv_path = Path(tmp) / "synthetic_packing_list.csv"
            csv_path.write_text(sample, encoding="utf-8-sig")
            report = audit_packing_list(csv_path)
            codes = {i["code"] for i in report["issues"]}
            expected_codes = {
                "missing_model_code",
                "missing_country_of_origin",
                "missing_weight_unit",
                "invalid_hs_code",
                "invalid_number",
                "total_mismatch",
                "weight_inversion",
                "mixed_qty_units",
                "mixed_weight_units",
                "ragged_row",
            }
            self.assertEqual(codes, expected_codes)
            self.assertTrue(
                any(
                    i["code"] == "invalid_number" and i["row"] == 5 and i["fields"] == ["unit_price"]
                    for i in report["issues"]
                )
            )

    def test_clean_file_exits_zero(self) -> None:
        script = Path(__file__).resolve().parent / "check_amazon_bom.py"
        sample = (
            "sku,model_code,qty,qty_unit,unit_price,line_total,net_weight_kg,gross_weight_kg,weight_unit,hs_code,country_of_origin\n"
            "DE-200,M-200,10,pcs,4.50,45.00,2.0,2.5,kg,85044095,CN\n"
        )
        with tempfile.TemporaryDirectory() as tmp:
            csv_path = Path(tmp) / "clean.csv"
            csv_path.write_text(sample, encoding="utf-8-sig")
            res = subprocess.run([sys.executable, str(script), str(csv_path)], capture_output=True, text=True)
            self.assertEqual(res.returncode, 0, res.stderr)
            payload = json.loads(res.stdout)
            self.assertEqual(payload["issue_count"], 0)
            self.assertEqual(payload["rows_checked"], 1)

    def test_issues_exit_three(self) -> None:
        script = Path(__file__).resolve().parent / "check_amazon_bom.py"
        sample = (
            "sku,model_code,qty,qty_unit,unit_price,line_total,net_weight_kg,gross_weight_kg,weight_unit,hs_code,country_of_origin\n"
            "DE-201,M-201,10,pcs,4.50,46.00,2.0,2.5,kg,85044095,CN\n"
        )
        with tempfile.TemporaryDirectory() as tmp:
            csv_path = Path(tmp) / "bad.csv"
            csv_path.write_text(sample, encoding="utf-8-sig")
            res = subprocess.run([sys.executable, str(script), str(csv_path)], capture_output=True, text=True)
            self.assertEqual(res.returncode, 3, res.stderr)
            payload = json.loads(res.stdout)
            self.assertEqual(payload["issues"][0]["code"], "total_mismatch")

    def test_missing_columns_and_duplicate_headers_exit_one(self) -> None:
        script = Path(__file__).resolve().parent / "check_amazon_bom.py"
        with tempfile.TemporaryDirectory() as tmp:
            p1 = Path(tmp) / "missing.csv"
            p1.write_text("sku,model_code\nA-1,M-1\n", encoding="utf-8-sig")
            r1 = subprocess.run([sys.executable, str(script), str(p1)], capture_output=True, text=True)
            self.assertEqual(r1.returncode, 1)
            self.assertIn("Missing columns", r1.stderr)

            p2 = Path(tmp) / "dup.csv"
            p2.write_text("sku,sku\nA-1,A-1\n", encoding="utf-8-sig")
            r2 = subprocess.run([sys.executable, str(script), str(p2)], capture_output=True, text=True)
            self.assertEqual(r2.returncode, 1)
            self.assertIn("Duplicate column headers", r2.stderr)


if __name__ == "__main__":
    unittest.main()
