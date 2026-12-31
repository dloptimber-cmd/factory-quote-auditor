#!/usr/bin/env python3
"""Regression tests for audit_factory_quote.py."""
from __future__ import annotations
import csv
import subprocess
import sys
import tempfile
import unittest
from decimal import Decimal
from pathlib import Path
from unittest import mock
import openpyxl

sys.path.insert(0, str(Path(__file__).resolve().parent))
import audit_factory_quote as afq


class TestFactoryQuoteAuditor(unittest.TestCase):
    def test_pdftotext_uses_utf8_encoding_and_replace(self):
        fake_proc = mock.Mock(stdout="型号 KX-200 检测报告")
        with mock.patch("subprocess.run", return_value=fake_proc) as mocked_run:
            out = afq.run_pdftotext(Path("dummy.pdf"))
            self.assertEqual(out, "型号 KX-200 检测报告")
            _, kwargs = mocked_run.call_args
            self.assertEqual(kwargs.get("encoding"), "utf-8")
            self.assertEqual(kwargs.get("errors"), "replace")
            self.assertTrue(kwargs.get("text"))

    def test_chinese_embedded_unit_boundaries(self):
        self.assertEqual(afq.extract_embedded_unit("300箱起订"), "箱")
        self.assertEqual(afq.extract_embedded_unit("500个装"), "个")
        self.assertEqual(afq.extract_embedded_unit("1000只/箱"), "只")
        self.assertEqual(afq.extract_embedded_unit("USD4.2/PC."), "pc")
        self.assertEqual(afq.extract_embedded_unit("200 pcs."), "pcs")
        self.assertEqual(afq.extract_embedded_unit("50 ctn."), "ctn")
        # Must not falsely match 'pc' inside 'package'
        self.assertEqual(afq.extract_embedded_unit("100 package"), "")

    def test_clean_unit_token_strips_punctuation(self):
        self.assertEqual(afq.UNIT_MAP.get(afq.clean_unit_token("pcs.")), "pcs")
        self.assertEqual(afq.UNIT_MAP.get(afq.clean_unit_token("CTN.")), "ctn")
        self.assertEqual(afq.UNIT_MAP.get(afq.clean_unit_token("箱。")), "ctn")

    def test_parse_money_tax_prefix_and_scientific(self):
        self.assertEqual(afq.parse_money("(含13%专票) USD4.2"), (Decimal("4.2"), "USD"))
        self.assertEqual(afq.parse_money("USD4.2/PC(含13%专票)"), (Decimal("4.2"), "USD"))
        self.assertEqual(afq.parse_money("1.5e3"), (Decimal("1500"), None))
        self.assertEqual(afq.parse_money("35 RMB"), (Decimal("35"), "CNY"))
        self.assertEqual(afq.detect_currency("单价(美元)"), "USD")

    def test_end_to_end_demo_and_row_currency_mismatch(self):
        with tempfile.TemporaryDirectory() as tmp:
            tmp_path = Path(tmp)
            res_demo = subprocess.run(
                [sys.executable, str(Path(afq.__file__).resolve()), "--make-demo"],
                cwd=tmp_path, capture_output=True, text=True, check=True,
            )
            self.assertIn("Created demo_quote.xlsx", res_demo.stdout)
            out_xlsx = tmp_path / "demo_audit.xlsx"
            res_run = subprocess.run(
                [
                    sys.executable, str(Path(afq.__file__).resolve()),
                    str(tmp_path / "demo_quote.xlsx"),
                    "--pdf", str(tmp_path / "demo_report.pdf"),
                    "--out", str(out_xlsx),
                ],
                cwd=tmp_path, capture_output=True, text=True, check=True,
            )
            self.assertIn("6 rows audited", res_run.stdout)

            wb = openpyxl.load_workbook(out_xlsx, data_only=True)
            rows = list(wb["Audit"].iter_rows(values_only=True))
            # Header + 6 data rows
            self.assertEqual(len(rows), 7)
            # Row 3: KX 200, unit "pcs." stripped cleanly -> OK
            self.assertEqual(rows[1][4], "pcs")
            self.assertEqual(rows[1][10], "OK")
            # Row 4: merged SKU, unit drift pcs->set
            self.assertIn("MERGED_SKU", rows[2][10])
            self.assertIn("UNIT_DRIFT(pcs->set)", rows[2][10])
            # Row 5: (含13%专票) USD4.20 parsed as 4.20, math mismatch +60.00
            self.assertEqual(Decimal(str(rows[3][6])), Decimal("4.2"))
            self.assertIn("MATH_MISMATCH(+60.00)", rows[3][10])
            # Row 6: TOTAL-200 survives footer filter
            self.assertEqual(rows[4][2], "TOTAL200")
            self.assertEqual(rows[4][10], "OK")
            # Row 7: 300箱起订 -> unit ctn, currency drift USD->CNY, SKU not in PDF
            self.assertEqual(rows[5][4], "ctn")
            self.assertIn("CURRENCY_DRIFT(USD->CNY)", rows[5][10])
            self.assertIn("SKU_NOT_IN_PDF", rows[5][10])
            # Row 8: unit price USD vs stated total RMB -> ROW_CURRENCY_MISMATCH
            self.assertIn("ROW_CURRENCY_MISMATCH(price=USD,total=CNY)", rows[6][10])
            # Cross-currency row must leave Delta blank (None), never 0
            self.assertIsNone(rows[6][9])

    def test_detect_format_currency(self):
        self.assertEqual(afq.detect_format_currency('[$$-409]#,##0.00'), "USD")
        self.assertEqual(afq.detect_format_currency('"¥"#,##0.00'), "CNY")
        self.assertEqual(afq.detect_format_currency('[$€-407]#,##0.00'), "EUR")
        self.assertIsNone(afq.detect_format_currency("General"))

    def test_gb18030_csv_and_mixed_implicit_currency(self):
        with tempfile.TemporaryDirectory() as tmp:
            tmp_path = Path(tmp)
            csv_path = tmp_path / "quote_gbk.csv"
            csv_path.write_bytes(
                "型号,数量,单价,小计\nKX-100,100个装,5.00,500.00\nKX-101,50箱起订,35 RMB,1750.00\n".encode("gb18030")
            )
            out_xlsx = tmp_path / "gbk_audit.xlsx"
            subprocess.run(
                [sys.executable, str(Path(afq.__file__).resolve()), str(csv_path), "--out", str(out_xlsx)],
                cwd=tmp_path, capture_output=True, text=True, check=True,
            )
            wb = openpyxl.load_workbook(out_xlsx, data_only=True)
            rows = list(wb["Audit"].iter_rows(values_only=True))
            self.assertEqual(rows[1][4], "pcs")
            self.assertEqual(rows[2][4], "ctn")
            self.assertIn("MIXED_IMPLICIT_CURRENCY(bare->CNY)", rows[2][10])


    def test_numeric_ranges_flag_and_skip_delta(self):
        cases = [
            ["KX-301", "100", "4.20-4.50", "420"],
            ["KX-302", "100", "USD 4.20~4.50", "420"],
            ["KX-303", "100", "4.20 - 4.50", "420"],
            ["KX-304", "100-200", "4.20", "420"],
            ["KX-305", "100", "4.20", "420~450"],
            ["KX-306", "100", "(含13%专票) USD4.20", "420"],
            ["KX-307", "1", "-4.20", "-4.20"],
        ]
        with tempfile.TemporaryDirectory() as tmp:
            tmp_path = Path(tmp)
            src = tmp_path / "ranges.csv"
            out = tmp_path / "ranges_audit.xlsx"
            with src.open("w", encoding="utf-8", newline="") as f:
                writer = csv.writer(f)
                writer.writerow(["型号", "数量", "单价 (USD)", "小计 (USD)"])
                writer.writerows(cases)
            subprocess.run(
                [sys.executable, str(Path(afq.__file__).resolve()), str(src), "--out", str(out)],
                cwd=tmp_path, capture_output=True, text=True, encoding="utf-8", check=True,
            )
            wb = openpyxl.load_workbook(out, data_only=True)
            rows = list(wb["Audit"].iter_rows(values_only=True))[1:]
            wb.close()
        expected = ["RANGE_PRICE(price)", "RANGE_PRICE(price)", "RANGE_PRICE(price)",
                    "RANGE_PRICE(qty)", "RANGE_PRICE(total)"]
        self.assertEqual(len(rows), len(cases))
        columns = {"price": 6, "qty": 3, "total": 7}
        for row, flag in zip(rows, expected):
            self.assertIn(flag, row[10])
            self.assertIsNone(row[9])
            if flag != "RANGE_PRICE(total)":
                self.assertIsNone(row[8])
            field = flag.split("(")[1].rstrip(")")
            self.assertIsNone(row[columns[field]])
        for row in rows[5:]:
            self.assertEqual(row[10], "OK")
            self.assertEqual(row[9], 0)


    def test_multi_price_slash_flags_and_skips_delta(self):
        cases = [
            ["KX-401", "100", "不含税4.2/含税4.75", "420"],
            ["KX-402", "100", "4.2/4.75", "420"],
            ["KX-403", "100", "USD 4.20 / USD 4.75", "420"],
            ["KX-404", "100", "不含税4.2／含税4.75", "420"],
            ["KX-405", "100", "4.20/pcs", "420"],
            ["KX-406", "100", "(含13%专票) USD4.20/个", "420"],
        ]
        with tempfile.TemporaryDirectory() as tmp:
            tmp_path = Path(tmp)
            src = tmp_path / "slash.csv"
            out = tmp_path / "slash_audit.xlsx"
            with src.open("w", encoding="utf-8", newline="") as f:
                writer = csv.writer(f)
                writer.writerow(["型号", "数量", "单价 (USD)", "小计 (USD)"])
                writer.writerows(cases)
            subprocess.run(
                [sys.executable, str(Path(afq.__file__).resolve()), str(src), "--out", str(out)],
                cwd=tmp_path, capture_output=True, text=True, encoding="utf-8", check=True,
            )
            wb = openpyxl.load_workbook(out, data_only=True)
            rows = list(wb["Audit"].iter_rows(values_only=True))[1:]
            wb.close()
        self.assertEqual(len(rows), len(cases))
        for row in rows[:4]:
            self.assertIn("MULTI_PRICE_SLASH", row[10])
            self.assertNotIn("MISSING_NUMERIC", row[10])
            self.assertIsNone(row[6])
            self.assertIsNone(row[8])
            self.assertIsNone(row[9])
        for row in rows[4:]:
            self.assertEqual(row[10], "OK")
            self.assertEqual(row[6], 4.2)
            self.assertEqual(row[9], 0)


if __name__ == "__main__":
    unittest.main(verbosity=2)
