"""验证原始竞品文件的交付门禁和输入规则。"""

import tempfile
import unittest
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook

from run_ai_competitor import FlowError, normalize_asin, output_path, validate_settings, workbook_summary


class AiCompetitorTests(unittest.TestCase):
    def test_single_asin_and_config(self):
        self.assertEqual(normalize_asin(" b0hc74bbhl "), "B0HC74BBHL")
        with self.assertRaises(ValueError):
            normalize_asin("B0HC74BBHL/B0FH9MPX1T")
        self.assertEqual(validate_settings("us", 50), ("US", 50))
        with self.assertRaises(ValueError):
            validate_settings("US", 25)

    def test_filename_does_not_overwrite(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            date = datetime(2026, 12, 18)
            first = output_path(root, "US", "B0HC74BBHL", date)
            first.touch()
            self.assertEqual(output_path(root, "US", "B0HC74BBHL", date).name,
                             "AI-Competitor-US-B0HC74BBHL-20261218-2.xlsx")

    def test_counts_actual_asins_and_preserves_original_bytes(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "report.xlsx"
            book = Workbook()
            sheet = book.active
            sheet.title = "Competitor Analysis"
            sheet.append(["图片", "ASIN", "月销量"])
            sheet.append([None, "B0HC74BBHL", 7])
            sheet.append([None, None, 100])
            sheet.append([None, "B0FH9MPX1T", None])
            book.save(path)
            before = path.read_bytes()
            self.assertEqual(workbook_summary(path)["data_rows"], 2)
            self.assertEqual(path.read_bytes(), before)

    def test_rejects_invalid_or_empty_competitor_file(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "report.xlsx"
            book = Workbook()
            book.active.title = "Competitor Analysis"
            book.active.append(["ASIN"])
            book.save(path)
            with self.assertRaisesRegex(FlowError, "没有有效商品"):
                workbook_summary(path)
            book.active.append(["INVALID"])
            book.save(path)
            with self.assertRaisesRegex(FlowError, "无效 ASIN"):
                workbook_summary(path)
            path.write_bytes(b"not an excel file")
            with self.assertRaises(FlowError):
                workbook_summary(path)


if __name__ == "__main__":
    unittest.main()
