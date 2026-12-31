from __future__ import annotations

import tempfile
import unittest
from copy import copy
from io import BytesIO
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.drawing.image import Image as ExcelImage
from openpyxl.styles import Alignment, Border, PatternFill, Side
from PIL import Image as PillowImage

from competitor_analysis.populate_basics import (
    competitor_asins,
    comparison_rich_text,
    excel_column_width_to_pixels,
    fit_image_to_cell,
    populate,
    prepare_competitor_layout,
    row_height_to_pixels,
    ensure_comparison_rows,
    comparison_display_value,
    fill_basic_fact_rows,
    normalize_selling_points,
    validate_chinese_selling_points,
)


class PopulateCompetitorBasicsTests(unittest.TestCase):
    def test_brand_names_are_not_added_to_competitor_asins(self):
        ws = Workbook().active
        ws['A1'] = '4. 竞品分析-US：B000000001/B000000002'
        ws['A2'] = '品牌'
        ws['C2'], ws['D2'] = 'Blazeavian', 'B012345678'
        ws['A4'] = '详情页链接'
        for column, asin in zip(('C', 'D'), ('B000000001', 'B000000002')):
            cell = ws[f'{column}4']
            cell.value = f'https://www.amazon.com/dp/{asin}'
            cell.hyperlink = cell.value
        self.assertEqual(['B000000001', 'B000000002'], competitor_asins(ws))

    def test_unlabelled_asin_and_product_links_remain_supported(self):
        ws = Workbook().active
        ws['C2'] = 'B000000001'
        ws['D2'] = 'https://www.amazon.com/dp/B000000002'
        self.assertEqual(['B000000001', 'B000000002'], competitor_asins(ws))

    def test_selling_points_must_be_chinese_one_by_one(self):
        self.assertEqual(
            normalize_selling_points("中文卖点\nEnglish raw listing"),
            ["中文卖点", "English raw listing"],
        )
        with self.assertRaisesRegex(ValueError, "第2条"):
            validate_chinese_selling_points(["中文卖点", "English raw listing"], "B000000001")

    def test_empty_selling_points_are_allowed_for_missing_source_evidence(self):
        validate_chinese_selling_points([], "B000000001")

    def test_chinese_count_before_english_material_is_highlighted(self):
        value = comparison_rich_text('3个PET框，20W功率，型号20Widget')
        red = [run.text for run in value if isinstance(run, TextBlock)]
        self.assertEqual(['3个', '20W'], red)

    def test_grouped_widths_split_without_widening_unused_tail(self):
        ws = Workbook().active
        ws.column_dimensions.group('C', 'G')
        ws.column_dimensions['C'].width = 30.625
        ws.column_dimensions.group('H', 'P')
        ws.column_dimensions['H'].width = 9
        ws.merge_cells('A1:G1')
        ws.merge_cells('C14:G14')
        prepare_competitor_layout(ws, list(range(3, 9)), summary_row=14)
        self.assertEqual(9, ws.column_dimensions['I'].width)
        self.assertEqual((9,16), (ws.column_dimensions['I'].min,ws.column_dimensions['I'].max))
        seen = set()
        for dim in ws.column_dimensions.values():
            columns = set(range(dim.min, dim.max + 1))
            self.assertFalse(seen & columns)
            seen.update(columns)
        for column in 'CDEFGH':
            self.assertEqual(30.625, ws.column_dimensions[column].width)

    def test_new_basic_rows_follow_labels_and_prefer_source_including_zero(self):
        ws = Workbook().active
        ws["A10"], ws["A11"], ws["A12"] = "销量", "价格", "上架时间"
        ws["C10"].fill = PatternFill("solid", fgColor="FFFF0000")
        before = copy(ws["C10"]._style)
        fill_basic_fact_rows(ws, 3, {"月销量": 0, "价格($)": None, "上架时间": "2026-03-20"},
                             {"monthly_sales": {"value": 999}, "price": {"value": 29.99}})
        self.assertEqual([0, 29.99, "2026-03-20"], [ws.cell(r, 3).value for r in (10, 11, 12)])
        self.assertEqual("月销量", ws["A10"].value)
        self.assertEqual("价格($)", ws["A11"].value)
        self.assertEqual(before, ws["C10"]._style)
        with self.assertRaisesRegex(ValueError, "缺少月销量"):
            fill_basic_fact_rows(ws, 4, {"ASIN": "B0AAAAAAAA"})

    def test_unknown_comparison_is_distinct_from_explicit_negative(self):
        for value in (None, "", " / ", "--", "N/A"):
            self.assertEqual("页面未明确说明是否支持湿食", comparison_display_value(value, "是否支持湿食"))
        self.assertEqual("页面未明确说明是否支持湿食", comparison_display_value("/", "支持湿食"))
        self.assertEqual("页面未明确说明电池容量", comparison_display_value(None, "电池容量"))
        for value in ("支持湿食", "不支持湿食", "页面未明确说明是否支持湿食", "80/250英尺"):
            self.assertEqual(value, comparison_display_value(value, "适用性"))
        self.assertEqual("0", comparison_display_value(0, "数量"))

    def test_comparison_capacity_moves_review_and_summary_with_styles(self):
        for count in (4, 5):
            with self.subTest(count=count):
                ws = Workbook().active
                ws["A9"] = "对比维度"
                ws.merge_cells("A9:A11")
                ws["A12"] = "评价分析"
                ws.merge_cells("A12:A13")
                ws["B12"], ws["B13"] = "优点", "缺点"
                ws["C12"] = "已有优点"
                ws["A14"] = "总结及改进方式"
                ws.merge_cells("A14:B14")
                ws.merge_cells("C14:G14")
                ws["C14"] = "已有总结"
                ws.row_dimensions[11].height = 108
                ws.row_dimensions[12].height = 267
                ws.row_dimensions[14].height = 198
                ws["C12"].fill = PatternFill("solid", fgColor="FFFF0000")
                ws["C14"].alignment = Alignment(wrap_text=True, vertical="center")
                before = {coord: copy(ws[coord]._style) for coord in ("C12", "C14")}
                ensure_comparison_rows(ws, count)
                extra = count - 3
                self.assertEqual("已有优点", ws.cell(12 + extra, 3).value)
                self.assertEqual("已有总结", ws.cell(14 + extra, 3).value)
                self.assertEqual(before["C12"], ws.cell(12 + extra, 3)._style)
                self.assertEqual(before["C14"], ws.cell(14 + extra, 3)._style)
                self.assertEqual(267, ws.row_dimensions[12 + extra].height)
                self.assertEqual(198, ws.row_dimensions[14 + extra].height)
                self.assertEqual(108, ws.row_dimensions[12].height)
                self.assertIn(f"A9:A{8 + count}", ws.merged_cells)
                self.assertIn(f"A{12 + extra}:A{13 + extra}", ws.merged_cells)
                self.assertIn(f"C{14 + extra}:G{14 + extra}", ws.merged_cells)
                before_rows = ws.max_row
                ensure_comparison_rows(ws, count)
                ensure_comparison_rows(ws, 2)
                self.assertEqual(before_rows, ws.max_row)

    def test_comparison_limit_rejects_six_and_does_not_expand_three(self):
        ws = Workbook().active
        ws["A6"], ws["A9"] = "对比维度", "评价分析"
        ensure_comparison_rows(ws, 3)
        self.assertEqual("评价分析", ws["A9"].value)
        for count in (0, 6):
            with self.assertRaisesRegex(ValueError, "1 到 5"):
                ensure_comparison_rows(ws, count)
        self.assertEqual("评价分析", ws["A9"].value)

    def test_comparison_values_are_red_without_highlighting_explanations(self):
        value = comparison_rich_text("219Wh/60000mAh；最长约 10 小时；支持直通供电")
        self.assertIsInstance(value, CellRichText)
        highlighted = [
            item.text
            for item in value
            if isinstance(item, TextBlock)
            and item.font.color is not None
            and item.font.color.rgb == "FFFF0000"
        ]
        self.assertEqual(highlighted, ["219Wh", "60000mAh", "10 小时"])

    def test_layout_uniformizes_added_columns_and_extends_merges(self):
        workbook = Workbook()
        worksheet = workbook.active
        worksheet.merge_cells("A1:G1")
        worksheet["A1"] = CellRichText(
            [
                TextBlock(InlineFont(rFont="Arial", b=True, color="FFFF0000"), "竞品分析"),
                "-US",
            ]
        )
        worksheet["A1"].fill = PatternFill("solid", fgColor="FFD9EAD3")
        worksheet["A1"].alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        thin = Side(style="thin", color="FF000000")
        worksheet["A1"].border = Border(left=thin, right=thin, top=thin, bottom=thin)
        worksheet.merge_cells("A11:B11")
        worksheet.merge_cells("C11:G11")
        worksheet.column_dimensions["C"].width = 30.625
        worksheet.column_dimensions["H"].width = 9
        worksheet.row_dimensions[2].height = 377
        worksheet.row_dimensions[11].height = 198

        prepare_competitor_layout(
            worksheet,
            list(range(3, 12)),
            summary_row=11,
        )

        self.assertTrue(
            all(
                worksheet.column_dimensions[chr(64 + column)].width == 30.625
                for column in range(3, 12)
            )
        )
        merges = {str(item) for item in worksheet.merged_cells.ranges}
        self.assertIn("A1:K1", merges)
        self.assertIn("A11:B11", merges)
        self.assertIn("C11:K11", merges)
        self.assertEqual(worksheet.row_dimensions[2].height, 377)
        self.assertEqual(worksheet.row_dimensions[11].height, 198)
        self.assertIsInstance(worksheet["A1"].value, CellRichText)
        self.assertEqual(worksheet["A1"].fill.fgColor.rgb, "FFD9EAD3")
        self.assertEqual(worksheet["A1"].alignment.horizontal, "left")
        self.assertEqual(worksheet["A1"].border.top.style, "thin")
        workbook.close()

    def test_populate_uses_source_main_images_and_preserves_dimensions(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            workbook_path = root / "input.xlsx"
            content_path = root / "content.json"
            output_path = root / "output.xlsx"
            cards_dir = root / "cards"
            cards_dir.mkdir()
            asins = [f"B0AAAA000{index}" for index in range(1, 7)]

            workbook = Workbook()
            competitor = workbook.active
            competitor.title = "US-竞品分析"
            competitor["A1"] = "竞品分析-US：" + "/".join(asins)
            competitor["A2"] = "产品图"
            competitor["A3"] = "详情页链接"
            competitor["A4"] = "评分/评论数"
            competitor["A5"] = "产品卖点"
            competitor["A6"] = "对比维度"
            competitor.merge_cells("A6:A8")
            competitor["A9"] = "评价分析"
            competitor["A11"] = "总结及改进方式"
            competitor.merge_cells("A1:G1")
            competitor.merge_cells("A11:B11")
            competitor.merge_cells("C11:G11")
            for column in range(3, 8):
                competitor.column_dimensions[chr(64 + column)].width = 30.625
            for column in range(8, 17):
                competitor.column_dimensions[chr(64 + column)].width = 9
            expected_heights = {
                1: 18,
                2: 377,
                3: 54,
                4: 52,
                5: 261,
                6: 127,
                7: 124,
                8: 108,
                9: 267,
                10: 233,
                11: 198,
            }
            for row, height in expected_heights.items():
                competitor.row_dimensions[row].height = height

            datasource = workbook.create_sheet("US-数据源")
            datasource.append(["图片", "ASIN", "商品详情页链接", "评分数", "评分"])
            image_file = root / "main.png"
            PillowImage.new("RGB", (200, 200), "blue").save(image_file)
            for index, asin in enumerate(asins, start=2):
                datasource.cell(index, 2, asin)
                datasource.cell(index, 3, f"https://www.amazon.com/dp/{asin}")
                datasource.cell(index, 4, 100)
                datasource.cell(index, 5, 4.5)
                datasource.add_image(ExcelImage(image_file), f"A{index}")

            product_payload = {
                "selling_points": ["200Wh 电池", "最长 10 小时续航", "USB-C接口100W功率"],
                "comparisons": [],
            }
            content_path.write_text(
                __import__("json").dumps(
                    {
                        "products": {asin: {**product_payload,
                                            "selling_points": product_payload["selling_points"] if asin != asins[-1] else []}
                                     for asin in asins},
                        "comparisons": [
                            {
                                "label": "容量与续航",
                                "values": {asin: "200Wh；最长约 10 小时" for asin in asins[:-1]},
                            }
                        ] * 5,
                    },
                    ensure_ascii=False,
                ),
                encoding="utf-8",
            )
            workbook.save(workbook_path)
            workbook.close()

            populate(workbook_path, content_path, cards_dir, output_path)

            checked = load_workbook(output_path, rich_text=True)
            try:
                worksheet = checked["US-竞品分析"]
                self.assertTrue(
                    all(
                        worksheet.column_dimensions[chr(64 + column)].width == 30.625
                        for column in range(3, 9)
                    )
                )
                self.assertEqual(
                    {row: worksheet.row_dimensions[row + 2 if row >= 9 else row].height for row in expected_heights},
                    expected_heights,
                )
                merges = {str(item) for item in worksheet.merged_cells.ranges}
                self.assertIn("A1:H1", merges)
                self.assertIn("C13:H13", merges)
                self.assertIn("A6:A10", merges)
                self.assertEqual("评价分析", worksheet["A11"].value)
                self.assertEqual("容量与续航", worksheet["B10"].value)
                self.assertEqual("页面未明确说明容量与续航", str(worksheet["H10"].value))
                self.assertEqual(len(worksheet._images), 6)
                self.assertEqual(str(worksheet['H5'].value), '未取得产品卖点资料')
                self.assertEqual(
                    {(image.width, image.height) for image in worksheet._images},
                    {(200, 200)},
                )
                self.assertIsInstance(worksheet["C6"].value, CellRichText)
                self.assertIn(
                    "FFFF0000",
                    {
                        item.font.color.rgb
                        for item in worksheet["C6"].value
                        if isinstance(item, TextBlock) and item.font.color
                    },
                )
            finally:
                checked.close()

    def test_product_card_display_fits_cell_without_resampling_media(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            image_path = root / "card.png"
            workbook_path = root / "output.xlsx"
            source = PillowImage.new("RGB", (249, 1266), "white")
            source.save(image_path)
            source.close()

            workbook = Workbook()
            worksheet = workbook.active
            worksheet.row_dimensions[2].height = 377
            worksheet.column_dimensions["C"].width = 30.625
            card = ExcelImage(image_path)
            fit_image_to_cell(card, worksheet, 2, 3)
            worksheet.add_image(card, "C2")

            available_width = excel_column_width_to_pixels(30.625) - 12
            available_height = row_height_to_pixels(377) - 12
            self.assertLessEqual(card.width, available_width)
            self.assertLessEqual(card.height, available_height)
            self.assertAlmostEqual(card.width / card.height, 249 / 1266, places=2)
            workbook.save(workbook_path)
            workbook.close()

            namespaces = {
                "xdr": "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing",
            }
            with ZipFile(workbook_path) as archive:
                drawing = ET.fromstring(archive.read("xl/drawings/drawing1.xml"))
                extent = drawing.find("xdr:oneCellAnchor/xdr:ext", namespaces)
                self.assertIsNotNone(extent)
                self.assertLessEqual(int(extent.attrib["cx"]) / 9525, available_width)
                self.assertLessEqual(int(extent.attrib["cy"]) / 9525, available_height)

                media_name = next(
                    name for name in archive.namelist()
                    if name.startswith("xl/media/") and name.endswith(".png")
                )
                with PillowImage.open(BytesIO(archive.read(media_name))) as embedded:
                    self.assertEqual(embedded.size, (249, 1266))


if __name__ == "__main__":
    unittest.main()
