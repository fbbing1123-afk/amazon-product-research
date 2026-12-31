"""用本地子进程验证调度、日志、失败恢复和串批拒绝，不访问真实网页。"""
import json
import importlib.util
from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import patch

from openpyxl import Workbook, load_workbook

from shared.research_workflow import Workflow, new_run, read_json, run_lock, sha, download_sources, workbook_context
from shared.quality_gates import QualityGateError


class ResearchWorkflowTests(unittest.TestCase):
    def setUp(self):
        self.temporary = tempfile.TemporaryDirectory()
        self.addCleanup(self.temporary.cleanup)
        self.root = Path(self.temporary.name)
        # 自动交付测试使用临时桌面，避免测试产物写入真实用户目录。
        home = patch('pathlib.Path.home', return_value=self.root)
        home.start()
        self.addCleanup(home.stop)
        self.source, self.directory = self.root/'input.xlsx', self.root/'batch'
        book = Workbook()
        sheet = book.active
        sheet.title = '测试-市场调研'
        sheet['A3'] = 'B011111111/B022222222'
        sheet = book.create_sheet('测试-竞品分析')
        sheet['A1'] = 'B033333333/B044444444/B033333333'
        sheet = book.create_sheet('商品-数据源')
        sheet.append(['ASIN', '品牌'])
        sheet.append(['B033333333', '真实品牌'])
        book.save(self.source)
        book.close()

    def recipe(self, code=None):
        # 真实启动一个独立进程，复制检查点且分别输出到标准输出/错误。
        code = code or ("import pathlib,shutil,sys; shutil.copyfile(sys.argv[1],sys.argv[2]); "
                        "print('真实输出'); print('真实诊断',file=sys.stderr)")
        return {'stages': {'keyword_research': {
            'commands': [{'argv': ['{python}', '-c', code, '{workbook}', '{attempt}/copied.xlsx']}],
            'workbook': '{attempt}/copied.xlsx'}}}

    def complete_preview(self, flow, retry=False):
        from shared.test_display_check import fake_render, feedback
        with patch('shared.display_check.render', side_effect=fake_render):
            self.assertEqual(2, flow.drive(self.recipe(), retry=retry))
        self.assertEqual(0, flow.drive(display_review=feedback(flow.state['display_check'])))

    def events(self):
        return [json.loads(line) for line in (self.directory/'events.jsonl').read_text(encoding='utf-8').splitlines()]

    def test_two_asin_groups_remain_distinct_and_source_untouched(self):
        before = sha(self.source)
        flow = new_run(self.source, self.directory)
        self.assertEqual(['B011111111', 'B022222222'], flow.state['context']['keyword_asins'])
        self.assertEqual(['B033333333', 'B044444444'], flow.state['context']['competitor_asins'])
        self.assertEqual(before, sha(self.source))
        with self.assertRaisesRegex(ValueError, '批次已存在'):
            new_run(self.source, self.directory)

    def test_keyword_retry_keeps_export_task_record_outside_attempt_directory(self):
        flow = new_run(self.source,self.directory,'keywords')
        for attempt in ('attempt-001','attempt-002'):
            recipe = flow.defaults('keyword_research',self.directory/'keyword_research'/attempt)
            argv = recipe['commands'][0]['argv']
            index = argv.index('--keyword-backfill-export-checkpoint')
            self.assertEqual(argv[index+1],str(self.directory/'keyword-export-task.json'))

    def test_missing_ai_task_stays_incomplete_and_forbids_skipping(self):
        flow = new_run(self.source, self.directory)
        with patch('shared.source_images.validate_source_images'):
            flow.accept('source_images', {'workbook': flow.state['snapshot']})
        with patch('shared.quality_gates.validate_keyword_research'):
            flow.accept('keyword_research', {'workbook': flow.state['snapshot']})
        self.assertEqual(2, flow.drive())
        task = read_json(self.directory/'next-task.json')
        self.assertEqual('category_layout', task['stage'])
        self.assertEqual('waiting_ai', flow.state['status'])
        with self.assertRaisesRegex(ValueError, '不能跳过'):
            flow.accept('review_analysis', {'workbook': flow.state['snapshot']})

    def test_real_process_logs_and_scoped_completion_resume_does_not_rerun(self):
        flow = new_run(self.source, self.directory, 'keywords')
        before = self.source.read_bytes()
        with patch('shared.quality_gates.validate_keyword_research'):
            self.complete_preview(flow)
            events_before = len([e for e in self.events() if e['event'] == 'command_started'])
            self.assertEqual(0, Workflow(self.directory).drive(self.recipe()))
        self.assertEqual(events_before, len([e for e in self.events() if e['event'] == 'command_started']))
        state = read_json(self.directory/'workflow.json')
        self.assertEqual('completed_scope', state['status'])
        self.assertEqual(before, self.source.read_bytes())
        record = state['stages']['keyword_research']['attempts'][0]['commands'][0]
        self.assertEqual(0, record['exit_code'])
        self.assertIn('真实输出', Path(record['stdout']).read_text(encoding='utf-8'))
        self.assertIn('真实诊断', Path(record['stderr']).read_text(encoding='utf-8'))
        self.assertTrue(Path(state['current_workbook']).exists())
        self.assertFalse((self.directory/'next-task.json').exists())

    def test_nonzero_exit_is_failed_and_never_auto_repeated(self):
        flow = new_run(self.source, self.directory, 'keywords')
        self.assertEqual(1, flow.drive(self.recipe("import sys; print('失败证据', file=sys.stderr); sys.exit(7)")))
        state = read_json(self.directory/'workflow.json')
        self.assertEqual('failed', state['stages']['keyword_research']['status'])
        self.assertEqual(7, state['stages']['keyword_research']['attempts'][0]['commands'][0]['exit_code'])
        task = read_json(self.directory/'next-task.json')
        self.assertEqual('RuntimeError', task['diagnostics']['error_type'])
        self.assertTrue(Path(task['diagnostics']['stderr']).is_file())
        self.assertEqual(1, Workflow(self.directory).drive(self.recipe()))
        self.assertEqual(1, len(read_json(self.directory/'workflow.json')['stages']['keyword_research']['attempts']))

    def test_exit_zero_with_failed_gate_is_incomplete_then_retry_recovers(self):
        flow = new_run(self.source, self.directory, 'keywords')
        with patch('shared.quality_gates.validate_keyword_research', side_effect=QualityGateError('keyword', ['缺少关键词'])):
            self.assertEqual(1, flow.drive(self.recipe()))
        self.assertEqual('failed', flow.state['status'])
        self.assertFalse(any(e['event'] == 'workflow_finished' for e in self.events()))
        with patch('shared.quality_gates.validate_keyword_research'):
            self.complete_preview(Workflow(self.directory), retry=True)
        self.assertEqual(2, len(read_json(self.directory/'workflow.json')['stages']['keyword_research']['attempts']))

    def test_timeout_records_real_command_and_failure(self):
        flow = new_run(self.source, self.directory, 'keywords')
        recipe = self.recipe('import time; time.sleep(2)')
        recipe['stages']['keyword_research']['commands'][0]['timeout'] = 0.05
        self.assertEqual(1, flow.drive(recipe))
        self.assertIn('超过', flow.state['stages']['keyword_research']['error'])
        self.assertTrue(any(e['event'] == 'command_finished' and e.get('error') for e in self.events()))

    def test_changed_input_or_successful_checkpoint_rejects_resume(self):
        flow = new_run(self.source, self.directory, 'keywords')
        with patch('shared.quality_gates.validate_keyword_research'):
            self.complete_preview(flow)
        Path(flow.state['current_workbook']).write_bytes(b'changed')
        with self.assertRaisesRegex(ValueError, '已变化'):
            Workflow(self.directory).drive()

    def test_wrong_source_or_asin_checkpoint_rejected(self):
        flow = new_run(self.source, self.directory)
        wrong = self.root/'wrong.xlsx'
        book = load_workbook(self.source)
        book['测试-市场调研']['A3'] = 'B055555555'
        book.save(wrong)
        book.close()
        with self.assertRaisesRegex(ValueError, '不一致'):
            flow.accept('source_images', {'workbook': str(wrong)})

    def test_explicit_reset_retains_outputs_and_does_not_mark_full_complete(self):
        flow = new_run(self.source, self.directory, 'keywords')
        with patch('shared.quality_gates.validate_keyword_research'):
            self.complete_preview(flow)
        output = Path(flow.state['current_workbook'])
        flow.reset('keyword_research', '重新采集本批关键词')
        self.assertTrue(output.exists())
        self.assertEqual('pending', flow.state['status'])
        self.assertEqual(flow.state['snapshot'], flow.state['current_workbook'])
        self.assertEqual('keyword_research', flow.next_stage())

    def test_lock_prevents_concurrent_writer(self):
        with run_lock(self.directory):
            with self.assertRaisesRegex(ValueError, '已有执行进程'):
                with run_lock(self.directory):
                    pass

    def test_failed_review_download_requires_inspection_before_retry(self):
        flow = new_run(self.source, self.directory, 'reviews')
        flow.state['stages']['review_download']['attempts'].append({'commands': []})
        self.assertIsNone(flow.defaults('review_download', self.directory/'retry'))

    def test_recipe_cannot_replace_final_gate(self):
        flow = new_run(self.source, self.directory, 'keywords')
        with self.assertRaisesRegex(ValueError, 'final'):
            flow.drive({'stages': {'final': {'commands': []}}})

    def test_empty_source_cannot_start_full_but_single_keyword_scope_can(self):
        book = load_workbook(self.source)
        book.remove(book['商品-数据源'])
        book.save(self.source)
        book.close()
        with self.assertRaisesRegex(ValueError, '数据源为空'):
            new_run(self.source, self.directory)
        self.assertEqual('keywords', new_run(self.source, self.directory, 'keywords').state['scope'])

    def test_failed_download_manifest_does_not_count_as_complete(self):
        manifest = self.root/'manifest.json'
        manifest.write_text(json.dumps({'reviews': {'B033333333': {'asin': 'B033333333', 'status': 'failed'}}}), encoding='utf-8')
        with self.assertRaisesRegex(ValueError, '一一对应'):
            download_sources({'manifests': [str(manifest)]}, self.root, ['B033333333', 'B044444444'])
        with self.assertRaisesRegex(ValueError, '尚未完成下载'):
            download_sources({'manifests': [str(manifest)]}, self.root, ['B033333333'])

    def test_source_image_representation_can_change_but_business_values_cannot(self):
        book = load_workbook(self.source)
        book['商品-数据源']['C2'] = '=_xlfn.DISPIMG("SOURCE_IMAGE",1)'
        book.save(self.source)
        before = workbook_context(self.source)
        book['商品-数据源']['C2'] = None
        floated = self.root/'floating.xlsx'
        book.save(floated)
        self.assertEqual(before, workbook_context(floated))
        book['商品-数据源']['B2'] = '其它品牌'
        book.save(floated)
        book.close()
        self.assertNotEqual(before, workbook_context(floated))

    def test_empty_source_strings_survive_excel_roundtrip_without_false_change(self):
        from zipfile import ZipFile
        from xml.etree import ElementTree as ET
        book = load_workbook(self.source)
        book['商品-数据源']['C2'] = ''
        book.save(self.source)
        book.close()
        # 复现WPS保存的显式空字符串，openpyxl再次保存时会将其转为None。
        with ZipFile(self.source) as archive:
            parts = {info.filename: archive.read(info.filename) for info in archive.infolist()}
        namespace = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
        root = ET.fromstring(parts['xl/worksheets/sheet3.xml'])
        cell = root.find(f'.//{{{namespace}}}c[@r="C2"]')
        ET.SubElement(ET.SubElement(cell, f'{{{namespace}}}is'), f'{{{namespace}}}t').text = ''
        parts['xl/worksheets/sheet3.xml'] = ET.tostring(root)
        with ZipFile(self.source, 'w') as archive:
            for name, payload in parts.items():
                archive.writestr(name, payload)
        book = load_workbook(self.source)
        self.assertEqual('', book['商品-数据源']['C2'].value)
        before = workbook_context(self.source)
        copied = self.root/'roundtrip.xlsx'
        book.save(copied)
        self.assertEqual(before, workbook_context(copied))
        book['商品-数据源']['C2'] = 0
        book.save(copied)
        self.assertNotEqual(before, workbook_context(copied))
        book['商品-数据源']['C2'] = ' '
        book.save(copied)
        book.close()
        self.assertNotEqual(before, workbook_context(copied))

    def finalizer(self):
        path = Path(__file__).resolve().parents[2]/'scripts/finalize_delivery.py'
        spec = importlib.util.spec_from_file_location('test_delivery_entry', path)
        module = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(module)
        return module

    def test_finalizer_rejects_incomplete_report_before_publishing(self):
        module = self.finalizer()
        output = self.root/'delivery.xlsx'
        argv = ['finalize_delivery.py', '--original', str(self.source), '--floating-workbook', str(self.source),
                '--output', str(output)]
        with patch.object(sys, 'argv', argv), \
             patch.object(module, 'validate_final_package', side_effect=QualityGateError('review', ['评价未完成'])), \
             patch.object(module, 'embed_final_images') as embed:
            with self.assertRaises(QualityGateError):
                module.main()
            embed.assert_not_called()
        self.assertFalse(output.exists())

    def test_finalizer_keeps_explicit_legacy_parameters_and_checks_both_versions(self):
        module = self.finalizer()
        for extra in ([], ['--embed-extra-sheet', '测试-市场调研']):
            argv = ['finalize_delivery.py', '--original', str(self.source), '--floating-workbook', str(self.source),
                    '--output', str(self.root/'delivery.xlsx'), *extra]
            with self.subTest(extra=extra), patch.object(sys, 'argv', argv), \
                 patch.object(module, 'validate_final_package', return_value=[]) as gate, \
                 patch.object(module, 'embed_final_images') as embed, \
                 patch.object(module, 'make_wps_embedded_version') as legacy:
                self.assertEqual(0, module.main())
                self.assertEqual(2, gate.call_count)
                self.assertEqual(bool(extra), legacy.called)
                self.assertEqual(not bool(extra), embed.called)


if __name__ == '__main__':
    unittest.main()
