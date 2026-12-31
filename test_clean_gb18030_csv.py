import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

from clean_gb18030_csv import clean_cell, clean_csv, decode_supplier_bytes


class TestCleanGB18030CSV(unittest.TestCase):
    def test_gb18030_invisible_chars_and_ragged_row(self) -> None:
        sample = (
            "SKU,品名,单价(USD)\n"
            "\ufeffA-101,　铝合金外壳\u200b ,4.20\n"
            "A-102,不锈钢螺丝,0.15,EXTRA\n"
        )
        with tempfile.TemporaryDirectory() as tmp:
            src = Path(tmp) / "kingdee.csv"
            dst = Path(tmp) / "clean.csv"
            src.write_bytes(sample.encode("gb18030"))

            enc, count, ragged = clean_csv(src, dst)
            self.assertEqual(enc, "gb18030")
            self.assertEqual(count, 3)
            self.assertEqual(ragged, [(3, 4, 3)])
            raw_out = dst.read_bytes()
            self.assertTrue(raw_out.startswith(b"\xef\xbb\xbf"))
            self.assertIn("A-101,铝合金外壳,4.20", raw_out.decode("utf-8-sig"))

    def test_utf8_without_bom_adds_bom_and_exits_zero(self) -> None:
        script = Path(__file__).resolve().parent / "clean_gb18030_csv.py"
        with tempfile.TemporaryDirectory() as tmp:
            src = Path(tmp) / "u8.csv"
            dst = Path(tmp) / "u8_out.csv"
            src.write_bytes("SKU,Name\nB-1,测试件\n".encode("utf-8"))
            res = subprocess.run(
                [sys.executable, str(script), str(src), str(dst)],
                capture_output=True,
                text=True,
            )
            self.assertEqual(res.returncode, 0, res.stderr)
            self.assertTrue(dst.read_bytes().startswith(b"\xef\xbb\xbf"))
            self.assertIn("Decoded as utf-8-sig", res.stdout)

    def test_semicolon_delimiter_and_ragged_exit_two(self) -> None:
        script = Path(__file__).resolve().parent / "clean_gb18030_csv.py"
        with tempfile.TemporaryDirectory() as tmp:
            src = Path(tmp) / "semi.csv"
            dst = Path(tmp) / "semi_out.csv"
            src.write_bytes("SKU;Name\nB-2;电机;EXTRA\n".encode("gb18030"))
            res = subprocess.run(
                [sys.executable, str(script), str(src), str(dst), "--delimiter", ";"],
                capture_output=True,
                text=True,
            )
            self.assertEqual(res.returncode, 2, res.stderr)
            self.assertIn("RAGGED ROW 2", res.stderr)

    def test_empty_csv_exits_one(self) -> None:
        script = Path(__file__).resolve().parent / "clean_gb18030_csv.py"
        with tempfile.TemporaryDirectory() as tmp:
            src = Path(tmp) / "empty.csv"
            dst = Path(tmp) / "empty_out.csv"
            src.write_bytes(b"")
            res = subprocess.run(
                [sys.executable, str(script), str(src), str(dst)],
                capture_output=True,
                text=True,
            )
            self.assertEqual(res.returncode, 1)
            self.assertIn("empty", res.stderr.lower())

    def test_clean_cell_strips_bom_zwsp_and_fullwidth_space(self) -> None:
        self.assertEqual(clean_cell("\ufeff\u3000SKU-9\u200b "), "SKU-9")

    def test_decode_supplier_bytes_prefers_utf8_sig(self) -> None:
        text, enc = decode_supplier_bytes("SKU,品名\n".encode("utf-8-sig"))
        self.assertEqual(enc, "utf-8-sig")
        self.assertEqual(text, "SKU,品名\n")


if __name__ == "__main__":
    unittest.main()
