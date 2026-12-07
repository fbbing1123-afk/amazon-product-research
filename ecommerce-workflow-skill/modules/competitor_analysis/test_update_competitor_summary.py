"""验证竞品总评只做增量替换和建议补充，并保护布局。"""
from pathlib import Path
import tempfile
import unittest

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill

from competitor_analysis.update_competitor_summary import apply_actions, update_summary


class UpdateCompetitorSummaryTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.source = self.root / 'source.xlsx'
        self.output = self.root / 'result.xlsx'
        book = Workbook()
        sheet = book.active
        sheet.title = '示例-竞品分析'
        sheet['A1'] = '竞品标题'
        sheet['A5'] = '总结及改进方式'
        sheet.merge_cells('A5:B5')
        sheet['C5'] = (
            '总结：本批33条评论中，5条差评集中在两款商品，主要涉及按压费力及首次使用损坏。\n'
            '改进方式：\n'
            '1. 标清孔距和适用画幅。\n'
            '2. 收紧钉槽及导向结构公差。'
        )
        sheet.merge_cells('C5:F5')
        sheet['C5'].font = Font(name='宋体', size=11, color='FFFF0000')
        sheet['C5'].fill = PatternFill('solid', fgColor='FFFFFFFF')
        sheet['C5'].alignment = Alignment(wrap_text=True, vertical='center')
        sheet.row_dimensions[5].height = 120
        sheet['G7'] = '其它页数据保持不变'
        book.save(self.source)
        book.close()

    def test_replaces_original_sentences_and_appends_missing_improvement(self):
        actions = {
            'replacements': [
                {'old': '33条评论中，5条差评集中在两款商品',
                 'new': '41条评论中，9条差评集中在三款商品'},
                {'old': '按压费力及首次使用损坏',
                 'new': '按压费力、钉子弯曲、弹簧断裂及首次使用损坏'},
            ],
            'append_improvements': ['强化钉夹弹簧并验证反复按压寿命。'],
        }
        before = self.source.read_bytes()
        result = update_summary(self.source, self.output, actions)
        self.assertEqual(before, self.source.read_bytes())
        self.assertEqual('C5', result['cell'])
        book = load_workbook(self.output, rich_text=True)
        try:
            sheet = book['示例-竞品分析']
            self.assertEqual(
                '总结：本批41条评论中，9条差评集中在三款商品，主要涉及按压费力、钉子弯曲、弹簧断裂及首次使用损坏。\n'
                '改进方式：\n'
                '1. 标清孔距和适用画幅。\n'
                '2. 收紧钉槽及导向结构公差。\n'
                '3. 强化钉夹弹簧并验证反复按压寿命。',
                sheet['C5'].value,
            )
            self.assertEqual(120, sheet.row_dimensions[5].height)
            self.assertIn('A5:B5', sheet.merged_cells)
            self.assertIn('C5:F5', sheet.merged_cells)
            self.assertEqual('FFFF0000', sheet['C5'].font.color.rgb)
            self.assertTrue(sheet['C5'].alignment.wrap_text)
            self.assertEqual('其它页数据保持不变', sheet['G7'].value)
        finally:
            book.close()

    def test_rejects_missing_or_duplicate_replacement_and_existing_addition(self):
        base = '总结：原总结。\n改进方式：\n1. 原建议。'
        for actions in (
            {'replacements': [{'old': '不存在', 'new': '新文字'}]},
            {'replacements': [{'old': '原建议。', 'new': '新建议。'},
                              {'old': '原建议。', 'new': '再次替换。'}]},
            {'append_improvements': ['原建议。']},
            {'unexpected': []},
        ):
            with self.subTest(actions=actions), self.assertRaises(ValueError):
                apply_actions(base, actions)

    def test_existing_output_is_not_overwritten(self):
        self.output.write_bytes(b'keep')
        with self.assertRaisesRegex(ValueError, '独立工作簿'):
            update_summary(self.source, self.output, {'append_improvements': ['新增建议。']})
        self.assertEqual(b'keep', self.output.read_bytes())


if __name__ == '__main__':
    unittest.main()
