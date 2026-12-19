"""验证拓展流量词的 ASIN 筛选及模板交接。"""
import json
import tempfile
import unittest
from pathlib import Path
from zipfile import ZipFile

from openpyxl import Workbook

from openpyxl.drawing.image import Image as ExcelImage
from PIL import Image

from select_keyword_asins import review_pages, rank_candidates, read_candidates, select_asins, write_template


FULL = {"整体造型": 3, "结构": 1, "布局": 0.5, "安装方式": 0.5,
        "核心功能": 1.5, "实际兼容性": 0.5, "主体材质": 0.5, "主要受力部件及耐用性": 0.5,
        "实际使用需求及可替代性": 1, "规格可比价格": 1}


class SelectionTests(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.root = Path(folder.name)
        self.path = self.root / "导出.xlsx"
        book = Workbook()
        ws = book.active
        ws.title = "Competitor Analysis"
        ws.append(["月销量", "价格", "ASIN", "核心产品名", "图片", "父ASIN"])
        self.main = "B000000000"
        self.competitors = [f"B0{i:08d}" for i in range(1, 13)]
        for i in reversed(range(12)):
            sales = "1,200" if i == 0 else 500 - i
            ws.append([sales, "$20", self.competitors[i], "配件" if i == 0 else "同类", None, "B011111111"])
        ws.append([300, "$20", self.competitors[1], "重复行"])
        ws.append(["--", "$20", "B099999999", "缺少销量"])
        ws.append([0, "$19", self.main, "主商品"])
        for row, color in [(2, "blue"), (13, "green"), (16, "red")]:
            path = self.root / f"{row}.png"
            Image.new("RGB", (60, 40), color).save(path)
            ws.add_image(ExcelImage(str(path)), f"E{row}")
        book.save(self.path)
        self.rows = read_candidates(self.path)

    def test_sales_order_and_review_images(self):
        primary, ranked = rank_candidates(self.rows, self.main.lower())
        self.assertEqual([r["asin"] for r in ranked], self.competitors)
        result = review_pages(self.path, self.root / "对照", primary, ranked)
        self.assertEqual(result["missing_images"], self.competitors[1:-1])
        self.assertEqual(len(result["pages"]), 2)
        for page, color in zip(result["pages"], [(0, 128, 0), (0, 0, 255)]):
            data = json.loads(Path(page).with_suffix(".json").read_text(encoding="utf-8"))
            self.assertEqual((data[0]["asin"], data[0]["price"]), (self.main, "$19"))
            with Image.open(page) as picture:
                self.assertEqual(picture.getpixel((150, 150)), (255, 0, 0))
                self.assertEqual(picture.getpixel((450, 150)), color)

    def test_threshold_and_sales_priority(self):
        low, exact, higher, last = self.competitors[:4]
        scores = {higher: {**FULL, "规格可比价格": 0}, last: FULL,
                  low: {**FULL, "整体造型": 1.99, "规格可比价格": 0},
                  exact: {**FULL, "实际使用需求及可替代性": 0, "规格可比价格": 0}}
        result = select_asins(self.rows, self.main, scores, count=2)
        self.assertEqual(result["keyword_asins"], [self.main, exact, higher])
        self.assertEqual([d["score"] for d in result["decisions"][:4]], [7.99, 8, 9, 10])
        self.assertEqual(result["fallback_asins"], [])
        result = select_asins(self.rows, self.main, {low: scores[low]})
        self.assertEqual(result["keyword_asins"], [self.main, low])
        self.assertEqual(result["shortfall"], 8)

    def test_fill_remaining_slots_by_score_then_sales(self):
        # 销量前四款均未到 8 分，后面的六款先入选。余下三个位置优先高分，再看销量。
        low, tie_first, tie_last, best = self.competitors[:4]
        first_round = self.competitors[4:10]
        scores = dict.fromkeys(first_round, FULL)
        scores.update({asin: {**FULL, "整体造型": value}
                       for asin, value in [(low, 0), (tie_last, 0.5), (best, 0.99), (tie_first, 0.5)]})
        result = select_asins(self.rows, self.main, scores)
        self.assertEqual(result["keyword_asins"], [self.main, *first_round, best, tie_first, tie_last])
        self.assertEqual(result["fallback_asins"], [best, tie_first, tie_last])
        self.assertEqual(result["shortfall"], 0)
        self.assertEqual(result["decisions"][3]["reason"], "按相似度补选")
        self.assertEqual(select_asins(self.rows, self.main, scores, count=8)["fallback_asins"],
                         [best, tie_first])

    def test_incomplete_or_invalid_points(self):
        for points in [{}, {**FULL, "布局": 0.6}, {**FULL, "安装方式": -0.1},
                       {**FULL, "结构": True}, {**FULL, "主体材质": float("nan")}]:
            with self.subTest(points=points), self.assertRaises(ValueError):
                select_asins(self.rows, self.main, {self.competitors[0]: points})

    def test_shortfall_and_tie(self):
        self.rows[0]["sales"] = self.rows[1]["sales"]
        scores = dict.fromkeys([self.main, *self.competitors[-2:], "B099999999"], FULL)
        result = select_asins(self.rows, self.main, scores)
        self.assertEqual(result["keyword_asins"], [self.main, *self.competitors[-2:][::-1]])
        self.assertEqual(result["shortfall"], 7)

    def test_wrong_batch_or_over_limit(self):
        with self.assertRaisesRegex(ValueError, "表外"):
            select_asins(self.rows, self.main, {"B099999998": FULL})
        with self.assertRaisesRegex(ValueError, "主商品"):
            select_asins(self.rows, "B099999998", {})
        with self.assertRaises(ValueError):
            select_asins(self.rows, self.main, {}, count=10)

    def test_template_roundtrip(self):
        template = Path(__file__).resolve().parents[1] / "assets" / "产品调研模板.xlsx"
        output = self.root / "反查.xlsx"
        # 最高销量为配件，由 AI 排除。乱序传入，主商品固定第一，依次取其余九款。
        result = select_asins(self.rows, self.main, dict.fromkeys(self.competitors[:0:-1], FULL))
        selected = result["keyword_asins"]
        self.assertEqual(selected, [self.main, *self.competitors[1:10]])
        self.assertEqual(result["shortfall"], 0)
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
