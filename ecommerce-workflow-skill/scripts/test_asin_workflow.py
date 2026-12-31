"""用离线商品表验证统一入口及各模块的独立边界。"""
from contextlib import redirect_stdout
from io import StringIO
from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import patch

from openpyxl import Workbook, load_workbook

import asin_workflow
from select_keyword_asins import ITEMS
from shared.research_workflow import main, read_json, write_json, Workflow


class AsinWorkflowTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)
        self.batch = self.root / 'batch'
        self.source = self.root / '商品.xlsx'
        self.asins = [f'B0{i:08}' for i in range(13)]
        self.primary = self.asins[0]
        book = Workbook()
        sheet = book.active
        sheet.append(['ASIN', '月销量', '价格(€)', '商品标题', '商品详情页链接'])
        for i, asin in enumerate(self.asins):
            sales = 100 - i if i <= 10 else (0 if i == 11 else '-')
            sheet.append([asin, sales, 9, '支架', f'https://www.amazon.de/dp/{asin}'])
        sheet.append([self.asins[1], 500])
        sheet.append(['INVALID', 100])
        book.save(self.source)
        book.close()
        self.scores = self.root / 'scores.json'
        self.review = dict(main=self.primary, weights=dict.fromkeys(ITEMS, 1),
                           matches={a: dict.fromkeys(ITEMS, 90 if i < 10 else 99)
                                    for i, a in enumerate(self.asins) if 1 <= i <= 10})
        write_json(self.scores, self.review)

    def invoke(self, action, *args):
        argv = ['run_research.py', action, '--run-dir', str(self.batch), *map(str, args)]
        with patch.object(sys, 'argv', argv), redirect_stdout(StringIO()):
            return main()

    def test_selection_checks_remaining_rows_and_keeps_full_market(self):
        with patch.object(asin_workflow, 'find_competitors') as find, patch.object(Workflow, 'drive') as drive:
            self.assertEqual(self.invoke('start', '--products', self.source, '--asin', self.primary,
                                         '--scope', 'select'), 2)
            late = self.asins[10]
            self.review['matches'].pop(late)
            write_json(self.scores, self.review)
            self.assertEqual(self.invoke('run', '--scores', self.scores), 2)
            self.assertEqual(read_json(self.batch / 'next-task.json')['pending'], [late])
            self.review['matches'][late] = dict.fromkeys(ITEMS, 99)
            write_json(self.scores, self.review)
            self.assertEqual(self.invoke('run', '--scores', self.scores), 0)
            result = read_json(self.batch / 'lists.json')
            self.assertEqual(result['market_asins'], self.asins)
            self.assertEqual(result['keyword_asins'], self.asins[:10])
            # 竞品分析页按月销量降序排列，主 ASIN 不再固定放第一位之外的特殊位置。
            self.assertEqual(result['competitor_asins'], [self.primary, *self.asins[1:6], late])
            self.assertFalse((self.batch / 'prepared.xlsx').exists())
            find.assert_not_called()
            drive.assert_not_called()

    def test_manual_targets_no_scoring_no_example_products(self):
        original = self.source.read_bytes()
        with patch.object(asin_workflow, 'select_asins') as score:
            self.assertEqual(self.invoke('start', '--products', self.source, '--scope', 'prepare',
                                         '--keyword-asins', self.asins[4], '--competitor-asins', self.asins[3],
                                         '--product-name', '支架'), 0)
            score.assert_not_called()
        book = load_workbook(self.batch / 'prepared.xlsx')
        self.assertEqual(book.worksheets[0]['A3'].value, '●竞品关键词反查 ' + self.asins[4])
        self.assertEqual(book.worksheets[1]['A1'].value, '4. 竞品分析-DE：' + self.asins[3])
        self.assertEqual(book.worksheets[2].max_row, 14)
        self.assertIsNone(book.worksheets[2]['C2'].fill.patternType)
        self.assertNotEqual(book.worksheets[2]['C2'].font.color and book.worksheets[2]['C2'].font.color.value,
                            'FFFF0000')
        self.assertEqual(book.worksheets[2]['C5'].fill.fgColor.rgb, 'FFFFA500')
        self.assertEqual(book.worksheets[2]['C6'].fill.fgColor.rgb, 'FFFFFF00')
        headers = {c.value: c.column for c in book.worksheets[2][1]}
        self.assertEqual(book.worksheets[2].cell(13, headers['月销量']).value, 0)
        self.assertIsNone(book.worksheets[2].cell(14, headers['月销量']).value)
        self.assertEqual([c.value for c in book.worksheets[2][1]][2:7],
                         ['ASIN', '月销量', '月销售额(€)', '价格(€)', '上架时间'])
        book.close()
        self.assertEqual(self.source.read_bytes(), original)

    def test_marks_actual_lists_and_clears_template_highlights(self):
        self.assertEqual(self.invoke('start', '--products', self.source, '--asin', self.primary,
                                     '--scope', 'prepare', '--scores', self.scores,
                                     '--product-name', '支架'), 0)
        pool = load_workbook(self.batch / 'candidates.xlsx')
        self.assertEqual(pool.active['B2'].font.color.rgb, 'FFFF0000')
        pool.close()
        book = load_workbook(self.batch / 'prepared.xlsx')
        sheet = book.worksheets[2]
        # 第十个候选仅进入竞品名单，靠前的候选有些同时参与两项。
        for row in list(sheet.rows)[1:]:
            asin = row[2].value
            for cell in row:
                if asin == self.primary:
                    self.assertEqual(cell.font.color.rgb, 'FFFF0000')
                    self.assertIsNone(cell.fill.patternType)
                elif asin in self.asins[1:6] or asin == self.asins[10]:
                    self.assertEqual(cell.fill.fgColor.rgb, 'FFFFA500')
                elif asin in self.asins[6:10]:
                    self.assertEqual(cell.fill.fgColor.rgb, 'FFFFFF00')
                else:
                    self.assertIsNone(cell.fill.patternType)
        book.close()

    def test_scopes_hand_off_only_requested_list(self):
        for scope, flag, stage in [('market', '--keyword-asins', 'source_images'),
                                   ('keywords', '--keyword-asins', 'keyword_research'),
                                   ('competitor', '--competitor-asins', 'review_download')]:
            with self.subTest(scope=scope), patch.object(Workflow, 'defaults', return_value=None):
                self.batch = self.root / scope
                self.assertEqual(self.invoke('start', '--products', self.source, '--scope', scope,
                                             flag, self.primary, '--product-name', '支架'), 2)
                state = read_json(self.batch / 'workflow.json')
                self.assertEqual(list(state['stages'])[0], stage)
                self.assertEqual(state['context']['keyword_asins'], [] if scope == 'competitor' else [self.primary])
                self.assertEqual(state['context']['competitor_asins'], [self.primary] if scope == 'competitor' else [])

    def test_direct_single_scope_skips_paid_search(self):
        for scope, flag in [('keywords', '--keyword-asins'), ('competitor', '--competitor-asins')]:
            self.batch = self.root / scope
            with patch.object(asin_workflow, 'find_competitors') as find, patch.object(Workflow, 'defaults', return_value=None):
                self.assertEqual(self.invoke('start', '--scope', scope, flag, self.primary,
                                             '--product-name', '支架'), 2)
                find.assert_not_called()
                state = read_json(self.batch / 'workflow.json')
                self.assertEqual(state['context']['source_asin_count'], 1)
                self.assertNotIn('market_research', state['stages'])

    def test_ambiguous_submission_does_not_repeat(self):
        with patch.object(asin_workflow, 'find_competitors', side_effect=TimeoutError) as find:
            self.assertEqual(self.invoke('start', '--asin', self.primary), 1)
            self.assertEqual(self.invoke('run'), 2)
            self.assertEqual(find.call_count, 1)
            self.assertEqual(read_json(self.batch / 'next-task.json')['stage'], 'recover_report')


if __name__ == '__main__':
    unittest.main()
