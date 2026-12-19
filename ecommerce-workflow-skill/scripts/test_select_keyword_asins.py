"""验证拓展流量词的 ASIN 筛选及模板交接。"""
import tempfile
import unittest
from pathlib import Path
from zipfile import ZipFile

from openpyxl import Workbook

from select_keyword_asins import read_candidates, select_asins, write_template


class SelectionTests(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.root = Path(folder.name)
        self.path = self.root / "导出.xlsx"
        book = Workbook()
        ws = book.active
        ws.title = "Competitor Analysis"
        ws.append(["月销量", "父ASIN", "ASIN", "核心产品名"])
        ws.append([99999, "B011111111", "B000000001", "主品另一变体"])
        ws.append([200, "B022222222", "B000000002", "小号"])
        ws.append(["1,200", "B022222222", "B000000003", "大号"])
        ws.append([30000, None, "B000000004", "配件"])
        ws.append(["--", None, "B000000005", "暂无销量"])
        ws.append([220, None, "B000000006", "同类甲"])
        ws.append([220, "", "B000000007", "同类乙"])
        ws.append([180, "", "B000000006", "重复行"])
        ws.append([0, "B011111111", "B000000000", "主商品"])
        book.save(self.path)
        self.rows = read_candidates(self.path)
        self.related = [r["asin"] for r in self.rows if r["name"] != "配件"]

    def test_rank_and_deduplicate(self):
        result = select_asins(self.rows, "b000000000", self.related)
        self.assertEqual(result["keyword_asins"], ["B000000000", "B000000003", "B000000006", "B000000007"])
        self.assertEqual(result["shortfall"], 2)
        self.assertEqual(len(result["decisions"]), len(self.rows))

    def test_only_competitors(self):
        result = select_asins(self.rows, "B000000000", self.related, count=2, include_main=False)
        self.assertEqual(result["keyword_asins"], ["B000000003", "B000000006"])
        self.assertEqual(result["shortfall"], 0)

    def test_wrong_batch(self):
        with self.assertRaisesRegex(ValueError, "表外"):
            select_asins(self.rows, "B000000000", ["B099999999"])
        with self.assertRaisesRegex(ValueError, "主商品"):
            select_asins(self.rows, "B099999999", self.related)

    def test_template_roundtrip(self):
        template = Path(__file__).resolve().parents[1] / "assets" / "产品调研模板.xlsx"
        output = self.root / "反查.xlsx"
        selected = ["B000000003", "B000000001"]
        write_template(template, output, selected)
        from shared.research_workflow import workbook_context
        before = workbook_context(template)
        after = workbook_context(output)
        self.assertEqual(after, {**before, "keyword_asins": selected})
        with ZipFile(template) as original, ZipFile(output) as result:
            self.assertEqual(original.namelist(), result.namelist())
            changed = [name for name in original.namelist() if original.read(name) != result.read(name)]
            self.assertEqual(len(changed), 1)
            self.assertTrue(changed[0].startswith("xl/worksheets/"))
        with self.assertRaises(ValueError):
            write_template(template, output, selected)


if __name__ == "__main__":
    unittest.main()
