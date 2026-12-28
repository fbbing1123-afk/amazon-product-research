"""验证写表和共用验收逐条阻止英文卖点，允许中文中的型号及单位。"""
from pathlib import Path
import tempfile
import unittest

from openpyxl import Workbook
from openpyxl.drawing.image import Image as ExcelImage
from PIL import Image

from shared.quality_gates import QualityGateError, validate_competitor_basics
from shared.selling_points import normalize_selling_points, validate_chinese_selling_points


class SellingPointGateTests(unittest.TestCase):
    def workbook(self, root, selling):
        book = Workbook()
        sheet = book.active
        sheet.title = '测试-竞品分析'
        sheet['A1'] = '竞品分析-US：B000000001'
        for row, label in {2: '详情页链接', 3: '产品图', 4: '评分/评论数',
                           5: '产品卖点', 6: '对比维度', 7: '评价分析'}.items():
            sheet.cell(row, 1, label)
        sheet['C2'] = 'https://www.amazon.com/dp/B000000001'
        sheet['C2'].hyperlink = sheet['C2'].value
        sheet['C4'], sheet['C5'] = '4.5 / 100', selling
        sheet['B6'], sheet['C6'] = '材质', '金属'
        picture = root / 'picture.png'
        Image.new('RGB', (40, 40), 'blue').save(picture)
        sheet.add_image(ExcelImage(str(picture)), 'C3')
        path = root / 'report.xlsx'
        book.save(path)
        book.close()
        return path

    def test_nested_newlines_cannot_hide_english_item(self):
        points = normalize_selling_points(['清理方便\nStainless steel body'])
        self.assertEqual(points, ['清理方便', 'Stainless steel body'])
        with self.assertRaisesRegex(ValueError, '第2条'):
            validate_chinese_selling_points(points, 'B000000001')

    def test_final_common_gate_rejects_english_and_mixed_items(self):
        for selling in ('1. Stainless steel body', '1. 清理方便\n2. Easy to clean'):
            with self.subTest(selling=selling), tempfile.TemporaryDirectory() as folder:
                path = self.workbook(Path(folder), selling)
                with self.assertRaisesRegex(QualityGateError, '必须逐条整理为中文'):
                    validate_competitor_basics(path)

    def test_final_gate_accepts_chinese_with_units_and_explicit_missing_evidence(self):
        for selling in ('1. 200Wh 电池\n2. USB-C接口100W功率', '页面未提供卖点资料'):
            with self.subTest(selling=selling), tempfile.TemporaryDirectory() as folder:
                path = self.workbook(Path(folder), selling)
                self.assertEqual(validate_competitor_basics(path).metrics['asins'], 1)


if __name__ == '__main__':
    unittest.main()
