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
from shared.research_workflow import main, read_json, write_json, Workflow, sha
from shared.module_timing import ModuleTimer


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
        sheet.append(['ASIN', '月销量', '价格(€)', '商品标题', '商品详情页链接', '评分'])
        for i, asin in enumerate(self.asins):
            sales = 100 - i if i <= 10 else (0 if i == 11 else '-')
            sheet.append([asin, sales, 9, '支架', f'https://www.amazon.de/dp/{asin}', 4.5])
        sheet.append([self.asins[1], 500])
        sheet.append(['INVALID', 100])
        book.save(self.source)
        book.close()
        self.scores = self.root / 'scores.json'
        self.review = dict(main=self.primary, weights=dict.fromkeys(ITEMS, 1),
                           matches={a: dict.fromkeys(ITEMS, 90 if i < 10 else 99)
                                    for i, a in enumerate(self.asins) if 1 <= i <= 10})
        write_json(self.scores, self.review)
        self.screening = self.root / 'screening.json'
        self.cleaning = dict(main=self.primary, site='DE', source_sha256=sha(self.source),
                             decisions={a: dict(status='保留', reason='用途和结构可比') for a in self.asins})
        write_json(self.screening, self.cleaning)

    def invoke(self, action, *args):
        argv = ['run_research.py', action, '--run-dir', str(self.batch), *map(str, args)]
        with patch.object(sys, 'argv', argv), redirect_stdout(StringIO()):
            return main()

    def test_selection_checks_remaining_rows_and_keeps_full_market(self):
        with patch.object(asin_workflow, 'find_competitors') as find, patch.object(Workflow, 'drive') as drive:
            self.assertEqual(self.invoke('start', '--products', self.source, '--asin', self.primary,
                                         '--scope', 'select'), 2)
            task = read_json(self.batch / 'next-task.json')
            self.assertEqual(task['stage'], 'screening')
            self.assertEqual(task['asins'], self.asins)
            self.assertEqual(task['source_sha256'], sha(self.source))
            self.assertFalse((self.batch / 'lists.json').exists())
            timer = ModuleTimer(self.batch)
            timing = timer.load()['steps']['prepare.screening']
            first_start = timing['sessions'][0]['started_at']
            self.assertEqual(timing['status'], 'waiting_ai')
            late = self.asins[10]
            self.review['matches'].pop(late)
            write_json(self.scores, self.review)
            self.assertEqual(self.invoke('run', '--screening', self.screening, '--scores', self.scores), 2)
            self.assertEqual(read_json(self.batch / 'next-task.json')['pending'], [late])
            self.review['matches'][late] = dict.fromkeys(ITEMS, 99)
            write_json(self.scores, self.review)
            self.assertEqual(self.invoke('run', '--scores', self.scores), 0)
            timing = timer.load()['steps']
            self.assertEqual(timing['prepare.screening']['sessions'][0]['started_at'], first_start)
            self.assertEqual(len(timing['prepare.screening']['sessions']), 1)
            self.assertEqual(timing['prepare.selection']['status'], 'succeeded')
            self.assertTrue(Path(timer.paths['csv']).exists())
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
                                     '--screening', self.screening,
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

    def test_cleaned_market_and_scoring_share_the_same_retained_list(self):
        excluded, uncertain, no_rating = self.asins[1], self.asins[10], self.asins[9]
        book = load_workbook(self.source)
        sheet = book.active
        sheet['B3'] = 999999
        sheet['F11'] = None
        sheet.cell(1, 7, '品牌')
        sheet.cell(3, 7, '不相关热销品牌')
        book.save(self.source)
        book.close()
        original = self.source.read_bytes()
        self.cleaning['source_sha256'] = sha(self.source)
        self.cleaning['decisions'][excluded] = dict(status='排除', reason='产品功能和购买目的不同')
        self.cleaning['decisions'][uncertain] = dict(status='不确定保留', reason='结构可能可替代', missing=['五点'])
        write_json(self.screening, self.cleaning)
        self.review['matches'].pop(excluded)
        self.review['matches'].pop(uncertain)
        self.review['excluded'] = {uncertain: '缺少结构证据，暂不能可靠评分'}
        write_json(self.scores, self.review)
        self.assertEqual(self.invoke('start', '--products', self.source, '--asin', self.primary,
                                     '--scope', 'prepare', '--screening', self.screening,
                                     '--scores', self.scores, '--product-name', '支架'), 0)
        result = read_json(self.batch / 'lists.json')
        self.assertNotIn(excluded, result['market_asins'])
        self.assertNotIn(excluded, result['competitor_asins'])
        self.assertNotIn('不相关热销品牌', result['scoring']['brand_selection']['brands'])
        for asin in (uncertain, no_rating, self.asins[11], self.asins[12]):
            self.assertIn(asin, result['market_asins'])
            self.assertNotIn(asin, result['competitor_asins'])
        from research_inputs import read_table
        cleaned, _, _ = read_table(self.batch / 'AI自动筛选数据源.xlsx')
        self.assertEqual(list(cleaned), result['market_asins'])
        self.assertEqual(cleaned[uncertain]['AI筛选状态'], '不确定保留')
        prepared, _, _ = read_table(self.batch / 'prepared.xlsx')
        self.assertEqual(list(prepared), result['market_asins'])
        self.assertEqual(self.source.read_bytes(), original)

    def test_cleaning_precedes_market_detail_export_and_resume_uses_only_retained_asins(self):
        book = load_workbook(self.source)
        book.active.title = 'Competitor Analysis'
        book.active['C1'] = '价格'
        book.save(self.source)
        book.close()
        excluded = self.asins[1]
        self.cleaning['source_sha256'] = sha(self.source)
        self.cleaning['decisions'][excluded] = dict(status='排除', reason='用途不相同')
        write_json(self.screening, self.cleaning)
        self.review['matches'].pop(excluded)
        write_json(self.scores, self.review)
        self.assertEqual(self.invoke('start', '--ai-export', self.source, '--asin', self.primary,
                                     '--site', 'DE', '--scope', 'prepare'), 2)
        self.assertEqual(read_json(self.batch / 'next-task.json')['stage'], 'screening')
        self.assertEqual(self.invoke('run', '--screening', self.screening), 2)
        task = read_json(self.batch / 'next-task.json')
        self.assertEqual(task['stage'], 'product_export')
        self.assertNotIn(excluded, task['asins'])
        self.assertEqual(self.invoke('run', '--product-export', self.source, '--scores', self.scores,
                                     '--product-name', '支架'), 0)
        self.assertNotIn(excluded, read_json(self.batch / 'lists.json')['competitor_asins'])

    def test_accepted_cleaning_is_pinned_during_resume(self):
        self.assertEqual(self.invoke('start', '--products', self.source, '--asin', self.primary,
                                     '--scope', 'select', '--screening', self.screening), 2)
        self.cleaning['decisions'][self.asins[1]]['status'] = '排除'
        write_json(self.screening, self.cleaning)
        self.assertEqual(self.invoke('run', '--scores', self.scores), 1)
        self.assertFalse((self.batch / 'lists.json').exists())

    def test_supplemented_star_rating_is_used_instead_of_original_placeholder(self):
        details = self.root / 'details.xlsx'
        book = load_workbook(self.source)
        book.active['F3'] = 4.9
        book.save(details)
        book.active['F3'] = '-'
        book.save(self.source)
        book.close()
        self.cleaning['source_sha256'] = sha(self.source)
        write_json(self.screening, self.cleaning)
        self.assertEqual(self.invoke('start', '--products', self.source, '--asin', self.primary,
                                     '--scope', 'prepare', '--screening', self.screening,
                                     '--product-export', details, '--scores', self.scores,
                                     '--product-name', '支架'), 0)
        from select_keyword_asins import read_candidates
        candidates = {r['asin']: r for r in read_candidates(self.batch / 'candidates.xlsx')}
        self.assertEqual(candidates[self.asins[1]]['rating'], 4.9)
        self.assertIn(self.asins[1], read_json(self.batch / 'lists.json')['competitor_asins'])

    def test_missing_main_is_fetched_before_screening_then_market_export_can_replace_it(self):
        full_details = self.root / 'full-details.xlsx'
        main_details = self.root / 'main-details.xlsx'
        book = load_workbook(self.source)
        book.save(full_details)
        book.active.title = 'Competitor Analysis'
        book.active['C1'] = '价格'
        book.active.delete_rows(2)
        book.save(self.source)
        book.close()
        book = Workbook()
        book.active.append(['ASIN', '月销量', '价格', '评分', '商品标题'])
        book.active.append([self.primary, 100, 9, 4.5, '主商品支架'])
        book.save(main_details)
        book.close()
        self.cleaning['source_sha256'] = sha(self.source)
        self.cleaning['decisions'].pop(self.primary)
        write_json(self.screening, self.cleaning)
        self.assertEqual(self.invoke('start', '--ai-export', self.source, '--asin', self.primary,
                                     '--site', 'DE', '--scope', 'prepare'), 2)
        self.assertEqual(read_json(self.batch / 'next-task.json')['asins'], [self.primary])
        self.assertEqual(self.invoke('run', '--product-export', main_details), 2)
        self.assertEqual(read_json(self.batch / 'next-task.json')['stage'], 'screening')
        self.assertEqual(self.invoke('run', '--screening', self.screening), 2)
        task = read_json(self.batch / 'next-task.json')
        self.assertEqual(task['stage'], 'product_export')
        self.assertEqual(task['asins'], self.asins)
        self.assertEqual(self.invoke('run', '--product-export', full_details, '--scores', self.scores,
                                     '--product-name', '支架'), 0)
        self.assertEqual(read_json(self.batch / 'lists.json')['market_asins'], self.asins)

    def test_all_zero_sales_keeps_market_and_reports_missing_brand_representative(self):
        book = load_workbook(self.source)
        book.active.cell(1, 7, '品牌')
        for row in range(2, 15):
            book.active.cell(row, 2, 0)
            book.active.cell(row, 7, 'Generic')
        book.save(self.source)
        book.close()
        self.cleaning['source_sha256'] = sha(self.source)
        write_json(self.screening, self.cleaning)
        self.assertEqual(self.invoke('start', '--products', self.source, '--asin', self.primary,
                                     '--scope', 'select', '--screening', self.screening), 0)
        result = read_json(self.batch / 'lists.json')
        self.assertEqual(result['market_asins'], self.asins)
        self.assertEqual(result['competitor_asins'], [self.primary])
        brand = result['scoring']['brand_selection']['brands']['Generic']
        self.assertIsNone(brand['representative_asin'])
        self.assertIn('reason', brand)

    def test_source_hyperlinks_survive_report_preparation_and_column_reordering(self):
        book = load_workbook(self.source)
        sheet = book.active
        sheet.cell(1, 7, '类目路径')
        sheet.cell(1, 8, '大类目')
        path_link = 'https://www.amazon.de/b?node=123456'
        category_link = 'https://www.amazon.de/gp/bestsellers/hi'
        sheet.cell(2, 7, 'Tools & Home Improvement:Accessories').hyperlink = path_link
        sheet.cell(2, 8, 'Tools & Home Improvement').hyperlink = category_link
        sheet.cell(2, 5).hyperlink = f'https://www.amazon.de/dp/{self.primary}'
        book.save(self.source)
        book.close()
        original = self.source.read_bytes()
        self.assertEqual(self.invoke('start', '--products', self.source, '--scope', 'prepare',
                                     '--keyword-asins', self.primary, '--competitor-asins', self.primary,
                                     '--product-name', '支架'), 0)
        result = load_workbook(self.batch / 'prepared.xlsx')
        source = next(s for s in result if s.title.endswith('数据源'))
        columns = {c.value: c.column for c in source[1]}
        self.assertEqual(source.cell(2, columns['类目路径']).hyperlink.target, path_link)
        self.assertEqual(source.cell(2, columns['大类目']).hyperlink.target, category_link)
        self.assertEqual(source.cell(2, columns['商品详情页链接']).hyperlink.target,
                         f'https://www.amazon.de/dp/{self.primary}')
        self.assertEqual(columns['月销量'], columns['ASIN'] + 1)
        result.close()
        self.assertEqual(self.source.read_bytes(), original)


if __name__ == '__main__':
    unittest.main()
