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
from shared.brand_selection import (
    normalize_brand, select_top_brand_asins, sort_asins_by_monthly_sales,
    deduplicate_competitor_brands, competitor_ineligibility,
)


STYLE = {"整体造型": 3, "结构": 1, "布局": 0.5, "安装方式": 0.5,
         "核心功能": 1.5, "实际兼容性": 0.5, "主体材质": 0.5, "主要受力部件及耐用性": 0.5,
         "实际使用需求及可替代性": 1, "规格可比价格": 1}
FULL = dict.fromkeys(STYLE, 100)


class SelectionTests(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.root = Path(folder.name)
        self.path = self.root / "导出.xlsx"
        book = Workbook()
        ws = book.active
        ws.title = "Competitor Analysis"
        ws.append(["月销量", "价格", "ASIN", "核心产品名", "图片", "父ASIN", "评分", "评分数"])
        self.main = "B000000000"
        self.competitors = [f"B0{i:08d}" for i in range(1, 13)]
        for i in reversed(range(12)):
            sales = "1,200" if i == 0 else 500 - i
            ws.append([sales, "$20", self.competitors[i], "配件" if i == 0 else "同类", None, "B011111111"])
        ws.append([300, "$20", self.competitors[1], "重复行"])
        ws.append(["--", "$20", "B099999999", "缺少销量"])
        ws.append([0, "$19", self.main, "主商品"])
        for row in range(2, ws.max_row + 1):
            ws.cell(row, 7, 4.5)
            ws.cell(row, 8, 12)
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

    def select(self, matches, count=9, weights=STYLE):
        return select_asins(self.rows, self.main, matches, count, weights=weights,
                            retained_asins={r['asin'] for r in self.rows},
                            weight_reason="模拟买家对产品造型与功能的不同偏好")

    def test_category_weights_change_primary_choice(self):
        a, b = self.competitors[:2]
        matches = {a: {**FULL, "整体造型": 20}, b: {**FULL, "核心功能": 20}}
        style = self.select(matches, count=1)
        tool = self.select(matches, count=1, weights={**STYLE, "整体造型": 1, "核心功能": 3.5})
        self.assertEqual(style["keyword_asins"], [self.main, b])
        self.assertEqual(tool["keyword_asins"], [self.main, a])
        self.assertEqual(tool["dimension_weights"]["产品功能"], 4)
        self.assertEqual(tool["decisions"][0]["match_percent"], 92)
        self.assertEqual(tool["decisions"][1]["score"], 7.2)

    def test_invalid_batch_weights(self):
        for weights in [{}, {**STYLE, "结构": 2}, {**STYLE, "结构": True},
                        {**STYLE, "结构": -1, "整体造型": 5}, {**STYLE, "结构": float("nan")}]:
            with self.subTest(weights=weights), self.assertRaises(ValueError):
                self.select({self.competitors[0]: FULL}, weights=weights)

    def test_threshold_and_sales_priority(self):
        low, exact, higher, last = self.competitors[:4]
        scores = {higher: {**FULL, "规格可比价格": 0}, last: FULL,
                  low: {**FULL, "结构": 0, "布局": 98, "规格可比价格": 0},
                  exact: {**FULL, "实际使用需求及可替代性": 0, "规格可比价格": 0}}
        result = self.select(scores, count=2)
        self.assertEqual(result["keyword_asins"], [self.main, exact, higher])
        self.assertEqual([d["score"] for d in result["decisions"][:4]], [7.99, 8, 9, 10])
        self.assertEqual(result["fallback_asins"], [])
        self.assertEqual(result["decisions"][1]["match_percent"], 80)
        result = self.select({low: scores[low]})
        self.assertEqual(result["keyword_asins"], [self.main, low])
        self.assertEqual(result["shortfall"], 8)

    def test_fill_remaining_slots_by_score_then_sales(self):
        # 销量前四款均未到 8 分，后面的六款先入选。余下三个位置优先高分，再看销量。
        low, tie_first, tie_last, best = self.competitors[:4]
        first_round = self.competitors[4:10]
        scores = dict.fromkeys(first_round, FULL)
        scores.update({asin: {**FULL, "整体造型": value}
                       for asin, value in [(low, 0), (tie_last, 20), (best, 30), (tie_first, 20)]})
        result = self.select(scores)
        self.assertEqual(result["keyword_asins"], [self.main, *first_round, best, tie_first, tie_last])
        self.assertEqual(result["fallback_asins"], [best, tie_first, tie_last])
        self.assertEqual(result["shortfall"], 0)
        self.assertEqual(result["decisions"][3]["reason"], "按相似度补选")
        self.assertEqual(self.select(scores, count=8)["fallback_asins"],
                         [best, tie_first])

    def test_incomplete_or_invalid_points(self):
        for points in [{}, {**FULL, "布局": 101}, {**FULL, "安装方式": -0.1},
                       {**FULL, "结构": True}, {**FULL, "主体材质": float("nan")}]:
            with self.subTest(points=points), self.assertRaises(ValueError):
                self.select({self.competitors[0]: points})

    def test_shortfall_and_tie(self):
        self.rows[0]["sales"] = self.rows[1]["sales"]
        scores = dict.fromkeys([self.main, *self.competitors[-2:], "B099999999"], FULL)
        result = self.select(scores)
        self.assertEqual(result["keyword_asins"], [self.main, *self.competitors[-2:][::-1]])
        self.assertEqual(result["shortfall"], 7)

    def test_wrong_batch_or_over_limit(self):
        with self.assertRaisesRegex(ValueError, "表外"):
            self.select({"B099999998": FULL})
        with self.assertRaisesRegex(ValueError, "主商品"):
            select_asins(self.rows, "B099999998", {}, weights=STYLE,
                         retained_asins={r['asin'] for r in self.rows}, weight_reason="按装饰需求选择")
        with self.assertRaises(ValueError):
            self.select({}, count=10)

    def test_brand_representatives_and_sales_order(self):
        self.assertEqual(normalize_brand("Generic"), "Generic")
        rows = [
            {"asin": "B000000005", "品牌": "品牌C", "月销量": 30, "row": 2},
            {"asin": "B000000001", "品牌": "品牌A", "月销量": 100, "row": 3},
            {"asin": "B000000002", "品牌": "品牌A", "月销量": 60, "row": 3},
            {"asin": "B000000003", "品牌": "品牌B", "月销量": 90, "row": 4},
            {"asin": "B000000004", "品牌": "品牌B", "月销量": 80, "row": 5},
            {"asin": "B000000005", "品牌": "品牌C", "月销量": 30, "row": 6},
            {"asin": "B000000006", "品牌": "Generic", "月销量": 999, "row": 7},
        ]
        selected = select_top_brand_asins(rows)
        self.assertEqual(selected["asins"], ["B000000006", "B000000001", "B000000003", "B000000005"])
        self.assertEqual(selected["labels"]["B000000001"], "品牌A（数量占比第一/月销量占比第三）")
        self.assertEqual(selected["brands"]["品牌C"]["count"], 1)
        self.assertEqual(selected["brands"]["Generic"]["representative_asin"], "B000000006")
        ordered = sort_asins_by_monthly_sales(
            ["B000000005", "B000000001", "B000000003"],
            {row["asin"]: row for row in rows},
        )
        self.assertEqual(ordered, ["B000000001", "B000000003", "B000000005"])

    def test_template_roundtrip(self):
        template = Path(__file__).resolve().parents[1] / "assets" / "产品调研模板.xlsx"
        output = self.root / "反查.xlsx"
        # 最高销量为配件，由 AI 排除。乱序传入，主商品固定第一，依次取其余九款。
        result = self.select(dict.fromkeys(self.competitors[:0:-1], FULL))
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

    def test_automatic_list_replaces_same_brand_scored_asin_with_sales_leader(self):
        rows = [
            {"asin": "B000000000", "brand": "主商品品牌", "sales": 1, "row": 2},
            {"asin": "B000000001", "brand": "品牌甲", "sales": 10, "row": 3},
            {"asin": "B000000002", "brand": "品牌甲", "sales": 1000, "row": 4},
            {"asin": "B000000003", "brand": "品牌乙", "sales": 500, "row": 5},
            {"asin": "B000000004", "brand": "品牌丙", "sales": 400, "row": 6},
            {"asin": "B000000005", "brand": "Generic", "sales": 1200, "row": 7},
        ]
        for row in rows:
            row.update(rank=row['row'] - 1, price=20, rating=4.5)
        result = select_asins(rows, 'B000000000', {
            'B000000001': FULL, 'B000000003': FULL,
        }, weights=STYLE, retained_asins={r['asin'] for r in rows})
        self.assertEqual(result['competitor_asins'], [
            'B000000005', 'B000000002', 'B000000003', 'B000000000'])
        self.assertEqual(result['brand_duplicates_removed'], ['B000000001'])
        self.assertEqual(result['brand_selection']['labels']['B000000002'],
                         '品牌甲（数量占比第一/月销量占比第二）')
        # 品牌去重只改变竞品分析，关键词反查继续遵循评分结果。
        self.assertIn('B000000001', result['keyword_asins'])

    def test_brand_dedup_keeps_main_and_highest_sales_without_combining_unknown_brands(self):
        products = {
            'B000000000': {'brand': '品牌甲', 'sales': 50},
            'B000000001': {'brand': '品牌甲', 'sales': 100},
            'B000000002': {'brand': '品牌甲', 'sales': 10},
            'B000000003': {'brand': '品牌乙', 'sales': 20},
            'B000000004': {'brand': '品牌乙', 'sales': 5},
            'B000000005': {'brand': None, 'sales': 3},
            'B000000006': {'brand': '页面未明确品牌', 'sales': None},
        }
        self.assertEqual(deduplicate_competitor_brands(products, products, main_asin='B000000000'), [
            'B000000001', 'B000000000', 'B000000003', 'B000000005', 'B000000006'])
        products['B000000000']['sales'] = 200
        self.assertEqual(deduplicate_competitor_brands(products, products, main_asin='B000000000'), [
            'B000000000', 'B000000003', 'B000000005', 'B000000006'])

    def test_excluded_sales_leader_cannot_return_through_brand_selection(self):
        rows = [dict(asin=f'B0{i:08}', brand=brand, sales=sales, rating=rating, row=i + 2, price=20)
                for i, (brand, sales, rating) in enumerate([
                    ('主品牌', 0, None), ('排除品牌', 90000, 5),
                    ('Generic', 800, 4.5), ('品牌甲', 700, 4.2), ('品牌乙', 600, 4),
                    ('品牌乙', 0, None), ('品牌丙', 100, 4.9)])]
        retained = {r['asin'] for r in rows} - {rows[1]['asin']}
        result = select_asins(rows, self.main, {rows[3]['asin']: FULL}, weights=STYLE,
                              retained_asins=retained)
        self.assertNotIn(rows[1]['asin'], result['competitor_asins'])
        self.assertNotIn('排除品牌', result['brand_selection']['brands'])
        self.assertIn(rows[2]['asin'], result['competitor_asins'])
        self.assertIn(self.main, result['competitor_asins'])
        self.assertEqual(result['brand_selection']['brands']['品牌乙']['count'], 2)

    def test_star_requirement_applies_to_scored_and_brand_candidates_only_for_competitors(self):
        no_rating, zero_rating, too_high, valid = self.competitors[:4]
        for row in self.rows:
            row['rating'] = {no_rating: None, zero_rating: 0, too_high: 6}.get(row['asin'], 4.5)
            row['review_count'] = 100
            row['brand'] = 'Generic' if row['asin'] in (no_rating, valid) else None
        result = self.select(dict.fromkeys((no_rating, zero_rating, too_high, valid), FULL))
        for asin in (no_rating, zero_rating, too_high):
            self.assertIn(asin, result['keyword_asins'])
            self.assertNotIn(asin, result['competitor_asins'])
        self.assertIn(valid, result['competitor_asins'])
        self.assertEqual(result['brand_selection']['brands']['Generic']['representative_asin'], valid)
        self.assertIn(self.main, result['competitor_asins'])

    def test_top_brand_without_eligible_product_records_gap_without_promoting_fourth_brand(self):
        rows = [dict(asin=f'B0{i:08}', brand=brand, sales=sales, rating=rating, row=i + 2, price=20)
                for i, (brand, sales, rating) in enumerate([
                    ('第一', 1000, None), ('第二', 900, 4.5), ('第三', 800, 4.5), ('第四', 100, 4.5)])]
        selected = select_top_brand_asins(rows, eligible_asins={r['asin'] for r in rows
                                                               if competitor_ineligibility(r) is None})
        self.assertEqual(selected['sales'], ['第一', '第二', '第三'])
        self.assertIsNone(selected['brands']['第一']['representative_asin'])
        self.assertIn('reason', selected['brands']['第一'])
        self.assertNotIn(rows[3]['asin'], selected['asins'])

    def test_rating_parsing_accepts_stars_and_rejects_review_counts_and_invalid_numbers(self):
        for rating in (4.5, '4,5', '4.5 out of 5 stars', '5つ星のうち4.5'):
            self.assertIsNone(competitor_ineligibility(dict(sales=1, rating=rating)))
        for rating in (None, '', '-', True, 0, -1, 6, '100', float('nan'), float('inf')):
            self.assertIsNotNone(competitor_ineligibility(dict(sales=1, rating=rating, review_count=50)))
        for sales in (0, None, -1):
            self.assertIsNotNone(competitor_ineligibility(dict(sales=sales, rating=5)))

    def test_unscored_uncertain_brand_representative_is_not_added(self):
        for row in self.rows:
            row['brand'] = 'Generic'
        asin = self.competitors[0]
        result = select_asins(self.rows, self.main, {}, weights=STYLE,
                              retained_asins={r['asin'] for r in self.rows}, unscored_asins=[asin])
        self.assertNotIn(asin, result['competitor_asins'])
        self.assertIn('资料不足', result['competitor_ineligible'][asin])

    def test_main_without_rating_does_not_displace_qualified_brand_representative(self):
        rows = [dict(asin=self.main, brand='Generic', sales=1000, rating=None, row=2, price=20),
                dict(asin=self.competitors[0], brand='Generic', sales=10, rating=4.5, row=3, price=20)]
        result = select_asins(rows, self.main, {}, weights=STYLE, retained_asins={r['asin'] for r in rows})
        self.assertEqual(result['competitor_asins'], [self.main, self.competitors[0]])


if __name__ == "__main__":
    unittest.main()
