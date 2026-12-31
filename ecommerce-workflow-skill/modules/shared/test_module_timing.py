"""验证模块计时、跨进程写入、断点续跑与原件保护，不连接浏览器。"""
from contextlib import ExitStack, nullcontext, redirect_stdout
from datetime import datetime, timedelta, timezone
import csv
import io
import importlib.util
import json
import os
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from unittest.mock import patch

from openpyxl import Workbook

from shared.module_timing import ModuleTimer, TIMING_DIR_ENV, TIMING_PARENT_ENV, timed_function, timing_environment
from shared.research_workflow import new_run, Workflow, main


class ModuleTimingTests(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.root = Path(temporary.name)
        self.instant = datetime(2026, 12, 31, 15, 59, tzinfo=timezone.utc)
        self.timer = ModuleTimer(self.root, clock=lambda: self.instant)

    def advance(self, seconds):
        self.instant += timedelta(seconds=seconds)

    def test_actual_start_end_duration_and_excel_readable_reports(self):
        self.timer.begin('keywords', 'keywords', '关键词搜索量及趋势')
        self.advance(62)
        self.timer.finish('keywords')
        row = self.timer.summary()['modules'][0]
        self.assertEqual(row['duration_seconds'], 62)
        self.assertEqual(row['finished_at'], self.instant.isoformat())
        paths = self.timer.export()
        raw = Path(paths['csv']).read_bytes()
        self.assertTrue(raw.startswith(b'\xef\xbb\xbf'))
        self.assertNotIn(b'\r\r\n', raw)
        with Path(paths['csv']).open(encoding='utf-8-sig', newline='') as handle:
            rows = list(csv.reader(handle))
        self.assertEqual(len(rows), 3)
        self.assertEqual(rows[1][5], '0小时1分2秒')
        self.assertIn('关键词搜索量及趋势', Path(paths['markdown']).read_text(encoding='utf-8'))

    def test_waiting_and_resume_keep_first_start_without_duplicate_sessions(self):
        self.timer.begin('stage', 'keywords', '关键词', status='waiting_ai')
        initial = self.timer.load()['steps']['stage']['sessions'][0]['started_at']
        self.advance(30)
        self.assertFalse(self.timer.begin('stage', 'keywords', '关键词', status='waiting_ai'))
        self.advance(15)
        self.timer.finish('stage')
        step = self.timer.load()['steps']['stage']
        self.assertEqual(len(step['sessions']), 1)
        self.assertEqual(step['sessions'][0]['started_at'], initial)
        self.assertEqual(self.timer.summary()['total']['duration_seconds'], 45)

    def test_result_returns_time_values_and_paths_from_same_saved_snapshot(self):
        self.timer.begin('keywords', 'keywords', '关键词搜索量及趋势')
        self.advance(65)
        self.timer.finish('keywords')
        result = self.timer.result()
        self.assertEqual(result['timing_reports'], self.timer.paths)
        self.assertEqual(result['timing_summary'], self.timer.load()['summary'])
        self.assertEqual(result['timing_summary']['details'][0]['duration_seconds'], 65)
        self.assertEqual(result['timing_summary']['modules'][0]['finished_at'], self.instant.isoformat())

    def test_failed_retry_excludes_inter_attempt_idle_but_preserves_span(self):
        self.timer.begin('retry', 'keywords', '关键词')
        self.advance(10)
        self.timer.finish('retry', status='failed')
        self.advance(50)
        self.timer.begin('retry', 'keywords', '关键词')
        self.advance(20)
        self.timer.finish('retry')
        summary = self.timer.summary()
        self.assertEqual(summary['total']['duration_seconds'], 30)
        self.assertEqual(summary['total']['span_seconds'], 80)
        self.assertEqual(summary['details'][0]['sessions'], 2)
        self.assertEqual(summary['total']['status'], 'succeeded')

    def test_overlapping_parent_children_and_different_modules_are_not_double_counted(self):
        self.timer.begin('parent', 'competitors', '评论预取')
        self.advance(10)
        self.timer.begin('parent.metrics', 'market', '整体指标')
        self.advance(10)
        self.timer.begin('parent.basics', 'competitors', '基础资料')
        self.advance(10)
        self.timer.finish('parent.metrics')
        self.advance(10)
        self.timer.finish('parent.basics')
        self.advance(10)
        self.timer.finish('parent')
        summary = self.timer.summary()
        self.assertEqual(summary['total']['duration_seconds'], 50)
        self.assertEqual([r['duration_seconds'] for r in summary['modules']], [20, 50])

    def test_reset_archives_only_requested_stage_and_descendants(self):
        for key, module in (('stage.keyword_research', 'keywords'), ('stage.keyword_research.function.trend', 'keywords'),
                            ('stage.category_layout', 'categories')):
            self.timer.begin(key, module, key)
            self.advance(2)
            self.timer.finish(key)
        self.timer.reset(['stage.keyword_research'], '重采关键词')
        state = self.timer.load()
        self.assertEqual(list(state['steps']), ['stage.category_layout'])
        self.assertEqual(len(state['history'][0]['steps']), 2)
        self.assertEqual(len(self.timer.summary()['modules']), 1)

    def test_old_import_has_unknown_start_and_never_uses_workflow_created_time(self):
        self.timer.finish('old', 'keywords', '导入旧成果')
        row = self.timer.summary()['details'][0]
        self.assertIsNone(row['started_at'])
        self.assertIsNone(row['duration_seconds'])
        self.assertTrue(row['missing_start'])
        self.assertIn('未记录开始时间', Path(self.timer.paths['markdown']).read_text(encoding='utf-8'))

    def test_completed_step_does_not_restart_or_change_finish_on_status_read(self):
        self.timer.begin('one', 'keywords', '一次')
        self.advance(3)
        self.timer.finish('one')
        before = self.timer.load()['steps']
        self.advance(100)
        self.assertFalse(self.timer.begin('one', 'keywords', '一次'))
        self.timer.finish('one')
        self.timer.export()
        self.assertEqual(before, self.timer.load()['steps'])
        self.assertEqual(self.timer.summary()['total']['duration_seconds'], 3)

    def test_unclosed_previous_process_is_marked_interrupted_on_resume(self):
        with patch('shared.module_timing.PROCESS_TOKEN', 'previous-process'):
            self.timer.begin('job', 'market', '市场')
        self.advance(10)
        self.timer.begin('job', 'market', '市场', restart=True)
        self.advance(5)
        self.timer.finish('job')
        sessions = self.timer.load()['steps']['job']['sessions']
        self.assertEqual(sessions[0]['status'], 'interrupted')
        self.assertEqual(len(sessions), 2)
        self.assertEqual(self.timer.summary()['total']['duration_seconds'], 15)

    def test_parent_acceptance_recovers_summary_keeps_failed_child_evidence(self):
        self.timer.begin('stage', 'market', '市场')
        self.timer.begin('stage.child', 'market', '图表')
        self.advance(2)
        self.timer.finish('stage.child', status='failed')
        self.advance(3)
        self.timer.finish('stage')
        summary = self.timer.summary()
        self.assertEqual(summary['modules'][0]['status'], 'succeeded')
        self.assertEqual(summary['details'][1]['status'], 'failed')

    def test_measure_propagates_errors_and_closes_timer(self):
        with self.assertRaisesRegex(RuntimeError, '业务失败'):
            with self.timer.measure('error', 'market', '统计'):
                self.advance(4)
                raise RuntimeError('业务失败')
        self.assertEqual(self.timer.summary()['total']['status'], 'failed')
        self.assertEqual(self.timer.summary()['total']['duration_seconds'], 4)

    def test_environment_inheritance_wrapper_and_restore(self):
        @timed_function('test', 'keywords', '测试函数')
        def add(value):
            return value + 1
        with patch.dict(os.environ, {TIMING_DIR_ENV: str(self.root), TIMING_PARENT_ENV: 'stage.keyword_research'}):
            with timing_environment(self.root / 'unused') as timer:
                self.assertEqual(add(2), 3)
                self.assertEqual(timer.directory, self.root)
            self.assertEqual(os.environ[TIMING_DIR_ENV], str(self.root))
        self.assertIn('stage.keyword_research.function.test', self.timer.load()['steps'])
        self.assertFalse((self.root/'unused').exists())

    def test_environment_failure_closes_dispatched_step_and_restores_variables(self):
        with patch.dict(os.environ, {TIMING_DIR_ENV: str(self.root), TIMING_PARENT_ENV: 'stage.keywords'}):
            with self.assertRaisesRegex(ValueError, '验收失败'):
                with timing_environment(self.root/'unused') as timer:
                    timer.begin('stage.keywords.step.validate', 'keywords', '验收')
                    raise ValueError('验收失败')
            self.assertEqual(os.environ[TIMING_DIR_ENV], str(self.root))
        self.assertEqual(self.timer.summary()['total']['status'], 'failed')
        self.assertIsNotNone(self.timer.summary()['total']['finished_at'])

    def test_parallel_processes_preserve_all_updates_and_valid_report(self):
        code = """from shared.module_timing import ModuleTimer
import sys
t=ModuleTimer(sys.argv[1])
for i in range(3):
    key=sys.argv[2]+str(i)
    with t.measure(key,'market',key):
        pass
"""
        processes = [subprocess.Popen([sys.executable, '-c', code, str(self.root), prefix],
                                      stdout=subprocess.PIPE, stderr=subprocess.PIPE) for prefix in ('one', 'two')]
        for process in processes:
            out, err = process.communicate(timeout=30)
            self.assertEqual(process.returncode, 0, (out, err))
        self.assertEqual(len(self.timer.load()['steps']), 6)
        self.assertTrue(all(s['status'] == 'succeeded' for s in self.timer.load()['steps'].values()))

    def test_prefetch_events_belong_to_actual_table_modules(self):
        from run_review_prefetch import record_timing
        record_timing(self.timer, 'stage.review_download', 'metrics_started', {})
        record_timing(self.timer, 'stage.review_download', 'category_started', {'row': 10})
        self.advance(7)
        record_timing(self.timer, 'stage.review_download', 'metrics_finished', {})
        record_timing(self.timer, 'stage.review_download', 'category_failed', {'row': 10})
        summary = self.timer.summary()
        self.assertEqual([r['module'] for r in summary['modules']],
                         ['2. 其他平台大类及细分类目节点', '3. 市场数据分析'])
        self.assertEqual(summary['total']['duration_seconds'], 7)
        self.assertEqual(summary['modules'][0]['status'], 'failed')


class TimingWorkflowIntegrationTests(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.root = Path(temporary.name)
        # 测试成品只能写入临时桌面。
        home = patch('pathlib.Path.home', return_value=self.root)
        home.start()
        self.addCleanup(home.stop)
        self.source, self.directory = self.root/'input.xlsx', self.root/'batch'
        book = Workbook()
        book.active.title = '测试-市场调研'
        book.active['A3'] = 'B011111111'
        book.save(self.source)
        book.close()

    def recipe(self, fail=False):
        code = """import os,shutil,sys
from shared.module_timing import ModuleTimer,TIMING_DIR_ENV
t=ModuleTimer(os.environ[TIMING_DIR_ENV])
with t.measure('stage.keyword_research.function.child','keywords','真实子进程'):
    shutil.copyfile(sys.argv[1],sys.argv[2])
"""
        if fail:
            code += 'raise RuntimeError("模拟失败")\n'
        return {'stages': {'keyword_research': {'commands': [{'argv': ['{python}', '-c', code, '{workbook}', '{attempt}/out.xlsx']}],
                                               'workbook': '{attempt}/out.xlsx'}}}

    def test_real_child_record_resume_and_reset_preserve_excel_bytes(self):
        before = self.source.read_bytes()
        flow = new_run(self.source, self.directory, 'keywords')
        with patch('shared.quality_gates.validate_keyword_research'):
            from shared.test_display_check import fake_render, feedback
            with patch('shared.display_check.render', side_effect=fake_render):
                self.assertEqual(flow.drive(self.recipe()), 2)
            self.assertEqual(flow.drive(display_review=feedback(flow.state['display_check'])), 0)
            state = flow.timer.load()['steps']
            final_before = Path(flow.state['current_workbook']).read_bytes()
            self.assertEqual(Workflow(self.directory).drive(self.recipe()), 0)
        self.assertIn('stage.keyword_research.function.child', state)
        self.assertEqual(state, flow.timer.load()['steps'])
        self.assertEqual(self.source.read_bytes(), before)
        self.assertEqual(Path(flow.state['current_workbook']).read_bytes(), final_before)
        flow.reset('keyword_research', '重采')
        self.assertEqual(flow.timer.load()['steps'], {})
        self.assertIn('stage.final.delivery', state)
        self.assertEqual(flow.timer.load()['history'][0]['steps'], state)

    def test_ai_waiting_resume_and_accept_close_same_interval(self):
        flow = new_run(self.source, self.directory, 'keywords')
        with patch.object(flow, 'defaults', return_value=None):
            self.assertEqual(flow.drive(), 2)
            first = flow.timer.load()['steps']['stage.keyword_research']['sessions'][0]['started_at']
            self.assertEqual(flow.drive(), 2)
        with patch('shared.quality_gates.validate_keyword_research'):
            flow.accept('keyword_research', {'workbook': str(self.source)})
        row = flow.timer.load()['steps']['stage.keyword_research']
        self.assertEqual(row['sessions'][0]['started_at'], first)
        self.assertEqual(len(row['sessions']), 1)
        self.assertIsNotNone(row['sessions'][0]['finished_at'])

    def test_failure_retry_uses_two_sessions_and_keeps_previous_record(self):
        flow = new_run(self.source, self.directory, 'keywords')
        self.assertEqual(flow.drive(self.recipe(fail=True)), 1)
        with patch('shared.quality_gates.validate_keyword_research'):
            from shared.test_display_check import fake_render, feedback
            resumed = Workflow(self.directory)
            with patch('shared.display_check.render', side_effect=fake_render):
                self.assertEqual(resumed.drive(self.recipe(), retry=True), 2)
            self.assertEqual(resumed.drive(display_review=feedback(resumed.state['display_check'])), 0)
        step = flow.timer.load()['steps']['stage.keyword_research']
        self.assertEqual([s['status'] for s in step['sessions']], ['failed', 'succeeded'])

    def test_old_checkpoint_import_keeps_missing_start_explicit(self):
        flow = new_run(self.source, self.directory, 'keywords')
        with patch('shared.quality_gates.validate_keyword_research'):
            flow.accept('keyword_research', {'workbook': str(self.source)})
        row = flow.timer.summary()['details'][0]
        self.assertIsNone(row['duration_seconds'])
        self.assertTrue(row['missing_start'])

    def test_timings_cli_only_exports_without_executing_business(self):
        new_run(self.source, self.directory, 'keywords')
        argv = ['run_research.py', 'timings', '--run-dir', str(self.directory)]
        with patch.object(sys, 'argv', argv), patch.object(Workflow, 'drive') as drive, redirect_stdout(io.StringIO()) as out:
            self.assertEqual(main(), 0)
        self.assertIn('timing_reports', json.loads(out.getvalue()))
        drive.assert_not_called()

    def test_normal_run_returns_module_and_function_times_in_completion_output(self):
        new_run(self.source, self.directory, 'keywords')
        recipe = self.root/'recipe.json'
        recipe.write_text(json.dumps(self.recipe()), encoding='utf-8')
        argv = ['run_research.py', 'run', '--run-dir', str(self.directory), '--recipe', str(recipe)]
        from shared.test_display_check import fake_render, feedback
        with patch('shared.display_check.render', side_effect=fake_render), patch.object(sys, 'argv', argv), \
                patch('shared.quality_gates.validate_keyword_research'), redirect_stdout(io.StringIO()) as out:
            self.assertEqual(main(), 2)
        waiting = json.loads(out.getvalue())
        self.assertEqual(waiting['next_stage'], 'display_check')
        self.assertEqual(waiting['timing_summary']['total']['status'], 'waiting_ai')
        review = self.root/'review.json'
        review.write_text(json.dumps(feedback(waiting['display_check'])), encoding='utf-8')
        with patch.object(sys, 'argv', [*argv[:4], '--display-review', str(review)]), redirect_stdout(io.StringIO()) as out:
            self.assertEqual(main(), 0)
        result = json.loads(out.getvalue())
        self.assertEqual(result['status'], 'completed_scope')
        self.assertIn('timing_reports', result)
        summary = result['timing_summary']
        self.assertEqual(summary['modules'][0]['module'], '1. 关键词搜索量及趋势')
        child = next(r for r in summary['details'] if r['key'].endswith('.function.child'))
        self.assertIsNotNone(child['started_at'])
        self.assertIsNotNone(child['finished_at'])
        self.assertIsNotNone(child['duration_seconds'])
        self.assertEqual(summary['total']['status'], 'succeeded')

    def test_standalone_quality_gate_failure_is_recorded_and_preserves_source(self):
        script = Path(__file__).resolve().parents[2]/'scripts/run_workflow.py'
        spec = importlib.util.spec_from_file_location('timing_test_workflow', script)
        workflow = importlib.util.module_from_spec(spec)
        with patch.dict(os.environ, {'ECOMMERCE_WORKFLOW_SKIP_VENV_REEXEC': '1'}):
            spec.loader.exec_module(workflow)
        before = self.source.read_bytes()
        argv = ['run_workflow.py', '--source', str(self.source), '--steps', 'keyword_research', '--site', 'US',
                '--name', '计时验证', '--output-dir', str(self.root/'cache'),
                '--final-output', str(self.root/'out.xlsx'), '--no-preserve-wps-images']
        with ExitStack() as stack, redirect_stdout(io.StringIO()):
            stack.enter_context(patch.dict(os.environ))
            os.environ.pop(TIMING_DIR_ENV, None)
            os.environ.pop(TIMING_PARENT_ENV, None)
            stack.enter_context(patch.object(sys, 'argv', argv))
            stack.enter_context(patch.object(workflow, 'run_keyword_research_step', return_value={'current_workbook': self.source}))
            stack.enter_context(patch.object(workflow, 'validate_step_input'))
            stack.enter_context(patch.object(workflow, 'workflow_power_hold', return_value=nullcontext()))
            stack.enter_context(patch.object(workflow, 'initialize_monitor'))
            stack.enter_context(patch.object(workflow, 'monitor_event'))
            stack.enter_context(patch.object(workflow, 'run_step_gate', side_effect=RuntimeError('验收失败')))
            with self.assertRaisesRegex(RuntimeError, '验收失败'):
                workflow.main()
        summary = ModuleTimer(self.root/'cache/计时验证_timing').summary()
        self.assertEqual(summary['modules'][0]['status'], 'failed')
        self.assertIsNotNone(summary['modules'][0]['finished_at'])
        self.assertEqual(self.source.read_bytes(), before)


if __name__ == '__main__':
    unittest.main()
