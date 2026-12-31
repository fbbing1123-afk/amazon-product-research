"""评价不能靠非空文字过关；必须覆盖全部商品、原文件和逐行合并数据。"""
from pathlib import Path
import json
import tempfile
import unittest
from unittest.mock import patch

from openpyxl import Workbook, load_workbook

from competitor_analysis.fill_review_batch import fill_batch
from competitor_analysis.sellersprite_review_analysis import make_packet
from shared.quality_gates import GateReport, QualityGateError, validate_competitor_review_analysis, validate_final_package
from shared.review_completion import validate_sources


class ReviewCompletionTests(unittest.TestCase):
    def setUp(self):
        self.temporary = tempfile.TemporaryDirectory()
        self.addCleanup(self.temporary.cleanup)
        self.root = Path(self.temporary.name)
        # 自动交付测试使用临时桌面，避免测试产物写入真实用户目录。
        home = patch('pathlib.Path.home', return_value=self.root)
        home.start()
        self.addCleanup(home.stop)
        self.asins = ['B012345678', 'B087654321']
        self.analyses = []
        for asin in self.asins:
            source = self.root / f'{asin}.xlsx'
            book = Workbook()
            sheet = book.active
            sheet.title = asin + '-Reviews(3)'
            sheet.append(['ASIN', '标题', '内容', 'VP评论', 'Vine Voice评论', '星级', '评论链接', '评论时间', '赞同数'])
            for number, rating in enumerate((5, 1, 2), 1):
                sheet.append([asin if number < 3 else None, '真实标题', '真实评论正文', 'Y' if number < 3 else '', '', rating,
                              f'https://www.amazon.com/gp/customer-reviews/R{number}', '2026-11-27', 3-number])
            book.save(source)
            book.close()
            packet = make_packet(source, asin)
            analysis = {k: packet[k] for k in ('schema', 'asin', 'packet_digest', 'source_file', 'source_sha256')}
            analysis.update(advantages=[{'text': '方便使用', 'review_numbers': [1]}],
                            disadvantages=[{'text': '做工粗糙', 'review_numbers': [1]}])
            self.analyses.append(analysis)
        self.template, self.report = self.root/'template.xlsx', self.root/'report.xlsx'
        book = Workbook()
        sheet = book.active
        sheet.title = '测试-竞品分析'
        sheet['A1'] = '/'.join(self.asins)
        sheet['A2'] = '详情页链接'
        for col, asin in enumerate(self.asins, 3):
            sheet.cell(2, col, f'https://www.amazon.com/dp/{asin}')
            sheet.column_dimensions[sheet.cell(2, col).column_letter].width = 30
        sheet['A5'], sheet['B5'], sheet['B6'] = '评价分析', '优点', '缺点'
        sheet['A7'] = '总结及改进方式'
        sheet.row_dimensions[5].height = sheet.row_dimensions[6].height = 100
        book.save(self.template)
        book.close()
        # 只隔离已另有测试的主图和基础字段，不替代评论来源与内容验收。
        self.basic = patch('shared.quality_gates.validate_competitor_basics',
                           side_effect=lambda path, **kw: GateReport('competitor_basics', path))
        self.basic.start()
        self.addCleanup(self.basic.stop)
        self.build()

    def build(self):
        self.report.unlink(missing_ok=True)
        fill_batch(self.template, self.report, self.analyses,
                   '总结：做工影响使用体验。\n改进方式：\n1. 改善做工。')

    def edit(self, function):
        book = load_workbook(self.report)
        function(book)
        book.save(self.report)
        book.close()

    def test_complete_sources_and_original_blank_variant_asins_pass(self):
        self.assertEqual({'products': 2, 'reviews': 6, 'sources': 2}, validate_sources(self.report, self.analyses))

    def test_missing_duplicate_and_other_product_analyses_fail(self):
        for analyses in (None, [], self.analyses[:1], [*self.analyses, self.analyses[0]]):
            with self.subTest(count=len(analyses or [])), self.assertRaises(ValueError):
                validate_sources(self.report, analyses)

    def test_missing_original_file_fails_even_if_source_sheet_complete(self):
        Path(self.analyses[0]['source_file']).unlink()
        with self.assertRaises(FileNotFoundError):
            validate_sources(self.report, self.analyses)

    def test_changed_original_file_rejects_old_analysis(self):
        source = Path(self.analyses[0]['source_file'])
        book = load_workbook(source)
        book.active['C2'] = '已被改变的评论'
        book.save(source)
        book.close()
        with self.assertRaisesRegex(ValueError, '变化|另一批次'):
            validate_sources(self.report, self.analyses)

    def test_empty_export_cannot_mean_zero_negative_reviews(self):
        analysis = self.analyses[0]
        source = Path(analysis['source_file'])
        book = load_workbook(source)
        book.active.delete_rows(2, 3)
        book.active.title = analysis['asin'] + '-Reviews(0)'
        book.save(source)
        book.close()
        packet = make_packet(source, analysis['asin'])
        analysis.update({k: packet[k] for k in ('packet_digest', 'source_sha256')})
        analysis.update(advantages=[], disadvantages=[])
        with self.assertRaisesRegex(ValueError, '导出为空'):
            validate_sources(self.report, self.analyses)

    def test_missing_source_sheet_or_extra_source_sheet_fails(self):
        self.edit(lambda b: b.create_sheet('旧-评价数据源'))
        with self.assertRaisesRegex(ValueError, '唯一'):
            validate_sources(self.report, self.analyses)
        self.edit(lambda b: (b.remove(b['旧-评价数据源']), b.remove(b['评价数据源'])))
        with self.assertRaises(ValueError):
            validate_sources(self.report, self.analyses)

    def test_dropped_or_tampered_source_row_fails(self):
        self.edit(lambda b: setattr(b['评价数据源']['D2'], 'value', '被改写的原文'))
        with self.assertRaisesRegex(ValueError, '与来源不符'):
            validate_sources(self.report, self.analyses)
        self.build()
        self.edit(lambda b: b['评价数据源'].delete_rows(7))
        with self.assertRaisesRegex(ValueError, '行列数量'):
            validate_sources(self.report, self.analyses)

    def test_nonempty_placeholder_or_wrong_percentage_does_not_pass(self):
        for value in ('/', '已完成', '做工粗糙（50%）'):
            self.edit(lambda b: setattr(b.active['C6'], 'value', value))
            with self.assertRaisesRegex(ValueError, '评价不一致'):
                validate_sources(self.report, self.analyses)

    def test_one_missing_advantage_and_summary_placeholder_fail(self):
        self.edit(lambda b: setattr(b.active['C5'], 'value', None))
        with self.assertRaisesRegex(QualityGateError, '优点未回填'):
            validate_competitor_review_analysis(self.report)
        self.build()
        self.edit(lambda b: setattr(b.active['C7'], 'value', '待完成'))
        with self.assertRaisesRegex(QualityGateError, '实际总结'):
            validate_competitor_review_analysis(self.report)

    def test_final_gate_requires_sources_by_default(self):
        with patch('shared.quality_gates.validate_keyword_research'), \
             patch('shared.quality_gates.validate_category_research'), \
             patch('shared.quality_gates.validate_overview_charts'), \
             patch('shared.quality_gates.validate_market_narrative'):
            with self.assertRaisesRegex(QualityGateError, '缺少本批评价分析'):
                validate_final_package(self.report)
            self.assertTrue(validate_final_package(self.report, review_analyses=self.analyses))

    def test_samples_without_specific_negative_reason_are_distinguished(self):
        self.analyses[0]['disadvantages'] = []
        self.analyses[0]['empty_reasons'] = {'disadvantages': '仅表达不满，没有具体原因'}
        self.build()
        self.assertEqual(6, validate_sources(self.report, self.analyses)['reviews'])
        book = load_workbook(self.report)
        self.assertEqual('无具体差评原因', book.active['C6'].value)
        book.close()

    def test_full_orchestration_requires_all_stages_and_revalidates_embedded_sources(self):
        from shared.research_workflow import new_run
        book = load_workbook(self.report)
        book.create_sheet('测试-市场调研')['A3'] = 'B011111111'
        source = book.create_sheet('商品-数据源')
        source.append(['ASIN', '图片'])
        source.append([self.asins[0], None])
        # 使用真实图片通过前置门禁，让此例实际走到全图嵌入和来源复验。
        from openpyxl.drawing.image import Image as ExcelImage
        from PIL import Image as PillowImage
        picture = self.root / 'source-product.png'
        PillowImage.new('RGB', (40, 40), 'blue').save(picture)
        source.add_image(ExcelImage(str(picture)), 'B2')
        book.save(self.report)
        book.close()
        files = []
        for analysis in self.analyses:
            path = self.root / (analysis['asin'] + '.json')
            path.write_text(json.dumps(analysis, ensure_ascii=False), encoding='utf-8')
            files.append(str(path))
        flow = new_run(self.report, self.root/'batch')
        snapshot = flow.state['snapshot']
        with patch('shared.quality_gates.validate_keyword_research'), \
             patch('shared.quality_gates.validate_category_layout'), \
             patch('shared.quality_gates.validate_category_research'), \
             patch('shared.quality_gates.validate_overview_charts'), \
             patch('shared.quality_gates.validate_market_narrative'), \
             patch('shared.quality_gates.validate_competitor_title_format'):
            for stage in list(flow.state['stages'])[:-1]:
                result = {'workbook': snapshot}
                if stage == 'review_download':
                    result['sources'] = self.analyses
                if stage == 'review_analysis':
                    result['analyses'] = files
                flow.accept(stage, result)
            self.assertEqual('final', flow.next_stage())
            self.assertNotEqual('completed', flow.state['status'])
            with self.assertRaisesRegex(ValueError, '不能导入完成标记'):
                flow.accept('final', {'workbook': snapshot})
            from shared.test_display_check import fake_render, feedback
            with patch('shared.display_check.render', side_effect=fake_render):
                self.assertEqual(2, flow.drive())
            plan = flow.state['display_check']
            self.assertEqual({p['id'] for p in plan['parts']}, {'market', 'competitor'})
            self.assertNotIn('delivery', flow.state)
            self.assertEqual(0, flow.drive(display_review=feedback(plan)))
        self.assertEqual('completed', flow.state['status'])
        self.assertEqual(6, validate_sources(Path(flow.state['current_workbook']), self.analyses)['reviews'])
        self.assertEqual(len(flow.state['stages'])-1, sum(json.loads(line)['event'] == 'checkpoint_imported'
                                for line in (flow.directory/'events.jsonl').read_text(encoding='utf-8').splitlines()))

    def test_valid_export_with_no_selected_negative_reviews_uses_slash(self):
        analysis = self.analyses[0]
        source = Path(analysis['source_file'])
        book = load_workbook(source)
        book.active['F3'] = 5
        book.save(source)
        book.close()
        packet = make_packet(source, analysis['asin'])
        analysis.update({k: packet[k] for k in ('packet_digest', 'source_sha256')})
        analysis['disadvantages'] = []
        self.build()
        self.assertEqual(6, validate_sources(self.report, self.analyses)['reviews'])
        book = load_workbook(self.report)
        self.assertEqual('/', book.active['C6'].value)
        book.close()

    def test_native_download_manifests_require_all_real_sources(self):
        from shared.research_workflow import download_sources
        manifest = self.root/'download-manifest.json'
        entries = [{**a, 'status': 'incomplete_translation'} for a in self.analyses]
        for payload in ({'reviews': {a['asin']: a for a in entries}}, {'products': entries}):
            manifest.write_text(json.dumps(payload, ensure_ascii=False), encoding='utf-8')
            sources = download_sources({'manifests': [str(manifest)]}, self.root, self.asins)
            self.assertEqual(self.asins, [s['asin'] for s in sources])
            self.assertEqual(6, sum(s['review_count'] for s in sources))
        entries[0]['source_sha256'] = 'changed'
        manifest.write_text(json.dumps({'products': entries}), encoding='utf-8')
        with self.assertRaisesRegex(ValueError, '指纹'):
            download_sources({'manifests': [str(manifest)]}, self.root, self.asins)

    def test_failed_batch_gate_does_not_publish_output(self):
        self.report.unlink()
        with patch('competitor_analysis.fill_review_batch.validate_competitor_review_analysis',
                   side_effect=QualityGateError('sources', ['缺少评论来源'])):
            with self.assertRaises(QualityGateError):
                self.build()
        self.assertFalse(self.report.exists())


if __name__ == '__main__':
    unittest.main()
