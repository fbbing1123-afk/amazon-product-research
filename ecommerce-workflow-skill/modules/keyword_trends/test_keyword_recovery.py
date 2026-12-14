"""验证刷新重查、逐词跳过、连续失败暂停及带缺项检查点的真实写表与接续。"""
import base64
from contextlib import ExitStack, nullcontext, redirect_stdout
import importlib.util
import io
import json
import os
from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import Mock, patch

from openpyxl import Workbook, load_workbook
from openpyxl.drawing.image import Image as ExcelImage
from PIL import Image, ImageDraw

from keyword_trends import sellersprite_playwright_runner as runner
from shared.keyword_recovery import copy_status, read_gaps, status_path, write_status
from shared.quality_gates import QualityGateError, validate_keyword_research
from shared.research_workflow import new_run


def success(keyword='good'):
    return {'keyword': keyword, 'status': 'success', 'trendStatus': 'success',
            'ppcStatus': 'success', 'amazonResultStatus': 'success', 'amazonResultCount': 123,
            'trendMonthly': [{'month': f'2025-{month:02d}', 'searchVolume': 100 + month} for month in range(1, 13)],
            'ppcWeekly': [{'week': '2026-11-23', 'bid': 1.2}], 'base64': 'aW1hZ2U='}


def failure(keyword='bad'):
    return {'keyword': keyword, 'status': 'failed', 'trendStatus': 'failed',
            'trendError': '搜索量趋势抽屉未打开', 'amazonResultStatus': 'not_attempted', 'attempts': 2}


class KeywordAttemptTests(unittest.TestCase):
    def setUp(self):
        self.stack = ExitStack()
        self.addCleanup(self.stack.close)
        for name in ('guard_manual_state', 'close_drawer_if_open', 'safe_auto_handle_page_issue',
                     'wait_loading_gone', 'ensure_sellersprite_site'):
            self.stack.enter_context(patch.object(runner, name))
        self.search = self.stack.enter_context(patch.object(runner, 'search_keyword'))
        self.amazon = self.stack.enter_context(patch.object(runner, 'extract_amazon_result',
                                                       return_value={'amazonResultStatus': 'success', 'amazonResultCount': 10}))
        self.page = Mock()
        self.job = {'keyword': 'test', 'output': 'unused.png'}

    def test_drawer_failure_refreshes_and_requeries_before_success(self):
        actions = []
        self.search.side_effect = lambda *_: actions.append('search')
        self.page.reload.side_effect = lambda **_: actions.append('reload')
        with patch.object(runner, 'collect_trend_result', side_effect=[TimeoutError('抽屉超时'), success()]):
            result = runner.process_keyword(self.page, self.job)
        self.assertEqual(actions, ['search', 'reload', 'search'])
        self.assertEqual(result['status'], 'success')
        self.assertEqual(result['attempts'], 2)
        self.amazon.assert_called_once()

    def test_two_failures_are_recorded_without_prompt_or_amazon_access(self):
        with patch.object(runner, 'collect_trend_result', side_effect=TimeoutError('抽屉超时')), \
             patch('builtins.input', side_effect=AssertionError('普通失败不应向用户索取操作')):
            result = runner.process_keyword(self.page, self.job)
        self.assertEqual(result['status'], 'failed')
        self.assertEqual(result['attempts'], 2)
        self.page.reload.assert_called_once()
        self.amazon.assert_not_called()

    def test_search_failure_also_refreshes_before_retry(self):
        self.search.side_effect = [TimeoutError('首行未加载'), None]
        with patch.object(runner, 'collect_trend_result', return_value=success()):
            result = runner.process_keyword(self.page, self.job)
        self.assertEqual(result['status'], 'success')
        self.page.reload.assert_called_once()

    def test_empty_ppc_history_without_error_is_not_an_interface_failure(self):
        data = {**success(), 'ppcStatus': 'not_available', 'ppcError': '', 'ppcWeekly': []}
        with patch.object(runner, 'collect_trend_result', return_value=data):
            result = runner.process_keyword(self.page, self.job)
        self.assertEqual(result['status'], 'success')
        self.page.reload.assert_not_called()

    def test_manual_challenge_preserves_page_without_refresh(self):
        with patch.object(runner, 'collect_trend_result', side_effect=runner.ManualActionRequired('验证码', 'captcha')):
            with self.assertRaises(runner.ManualActionRequired):
                runner.process_keyword(self.page, self.job)
        self.page.reload.assert_not_called()
        self.amazon.assert_not_called()

    def test_ambiguous_dialog_is_preserved_without_query_or_refresh(self):
        with patch.object(runner, 'safe_auto_handle_page_issue', return_value={
            'reason': 'modal', 'recovered': False, 'needs_codex': True,
        }):
            result = runner.process_keyword(self.page, self.job)
        self.assertEqual('failed', result['status'])
        self.assertTrue(result['page_recovery']['needs_codex'])
        self.page.reload.assert_not_called()
        self.search.assert_not_called()

    def test_persistent_notice_uses_only_existing_refresh_budget(self):
        with patch.object(runner, 'safe_auto_handle_page_issue', return_value={
            'reason': 'modal', 'recovered': False, 'needs_codex': False,
        }):
            result = runner.process_keyword(self.page, self.job)
        self.assertEqual('failed', result['status'])
        self.page.reload.assert_called_once()
        self.search.assert_not_called()

    def test_failure_evidence_is_captured_before_existing_refresh(self):
        actions = []
        self.page.reload.side_effect = lambda **_: actions.append('reload')
        with patch.object(runner, 'capture_failure', side_effect=lambda *a, **k: actions.append('evidence') or 'fixture.json'), \
             patch.object(runner, 'collect_trend_result', side_effect=[TimeoutError('first'), success()]):
            result = runner.process_keyword(self.page, self.job, failure_evidence_dir=Path('unused-fixture'))
        self.assertEqual(['evidence', 'reload'], actions)
        self.assertEqual(['fixture.json'], result['failure_evidence'])
        self.assertEqual('success', result['status'])


class KeywordBatchTests(unittest.TestCase):
    def run_batch(self, outcomes):
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        root = Path(temporary.name)
        path = root/'results.json'
        page = Mock()
        context = Mock(__enter__=Mock(return_value=Mock()), __exit__=Mock(return_value=False))
        calls = []
        def process(_page, job, **kwargs):
            # 下一词开始前，上一个词已实际落盘。
            if calls:
                self.assertEqual(len(json.loads(path.read_text(encoding='utf-8'))['results']), len(calls))
            value = outcomes[len(calls)]
            calls.append(job['keyword'])
            if isinstance(value, Exception):
                raise value
            return {**job, **(success(job['keyword']) if value else failure(job['keyword']))}
        with ExitStack() as stack:
            stack.enter_context(patch.object(runner, 'require_sync_playwright', return_value=Mock(return_value=context)))
            stack.enter_context(patch.object(runner, 'connect_cdp', return_value=(Mock(), Mock(), page)))
            for name in ('navigate_sellersprite_tool', 'sleep', 'ensure_sellersprite_site', 'disconnect_browser'):
                stack.enter_context(patch.object(runner, name))
            stack.enter_context(patch.object(runner, 'write_chart_png', side_effect=lambda _, output: output.write_bytes(b'current image')))
            stack.enter_context(patch.object(runner, 'process_keyword', side_effect=process))
            with redirect_stdout(io.StringIO()):
                result = runner.run_sellersprite_workflow(root, [f'word{i}' for i in range(len(outcomes))], 'test', path)
        return result, json.loads(path.read_text(encoding='utf-8')), calls, root

    def test_isolated_failures_continue_and_success_resets_counter(self):
        result, payload, calls, root = self.run_batch([False, False, True, False, False, True])
        self.assertEqual(result.returncode, 0)
        self.assertEqual(len(calls), 6)
        self.assertEqual(payload['successCount'], 2)
        self.assertFalse(payload['halted'])
        self.assertTrue((root/'test-word2-chart.png').exists())

    def test_three_consecutive_failures_stop_before_next_word(self):
        result, payload, calls, root = self.run_batch([True, False, False, False, True])
        self.assertEqual(result.returncode, 1)
        self.assertEqual(len(calls), 4)
        self.assertEqual(payload['haltReason'], 'consecutive_keyword_failures')
        self.assertEqual(payload['results'][-1]['status'], 'not_attempted')
        self.assertTrue((root/'test-word0-chart.png').exists())

    def test_single_failed_word_is_never_logged_as_success(self):
        result, payload, _, _ = self.run_batch([False])
        self.assertEqual(result.returncode, 0)
        self.assertEqual(payload['successCount'], 0)
        self.assertEqual(json.loads(result.stdout)['status'], 'failed')

    def test_challenge_stops_immediately_and_keeps_previous_success(self):
        result, payload, calls, root = self.run_batch([True, runner.ManualActionRequired('验证码', 'captcha'), True])
        self.assertEqual(result.returncode, 1)
        self.assertEqual(len(calls), 2)
        self.assertEqual(payload['successCount'], 1)
        self.assertTrue((root/'test-word0-chart.png').exists())


class KeywordCheckpointTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        spec = importlib.util.spec_from_file_location('keyword_recovery_cli', Path(runner.__file__).with_name('excel-sellersprite-trends.py'))
        cls.cli = importlib.util.module_from_spec(spec)
        sys.modules[spec.name] = cls.cli
        spec.loader.exec_module(cls.cli)

    def setUp(self):
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.root = Path(temporary.name)
        self.source = self.root/'input.xlsx'
        self.image = self.root/'trend.png'
        with Image.new('RGB', (3072, 840), 'white') as picture:
            ImageDraw.Draw(picture).rectangle((80, 80, 2900, 750), fill='blue')
            picture.save(self.image)
        book = Workbook()
        sheet = book.active
        sheet.title = '测试-市场调研'
        sheet['A3'] = 'B011111111'
        for index, label in enumerate(['关键词', '搜索趋势', '', '', '趋势旺季', '站内结果呈现', '淡季月搜索量', '旺季月搜索量', '旺季竞价'], 1):
            sheet.cell(4, index, label)
        for row, keyword in enumerate(['bad', 'good', 'another'], 5):
            sheet.cell(row, 1, keyword + '\n（中文注释）').hyperlink = f'https://www.amazon.com/s?k={keyword}'
            for column in range(5, 10):
                sheet.cell(row, column, 999)
            image = ExcelImage(str(self.image))
            image.width, image.height = 200, 75
            sheet.add_image(image, f'B{row}')
        sheet['A8'] = '2. 所属平台分类及常用分类节点'
        book.create_sheet('测试-竞品分析')['A1'] = 'B033333333'
        data = book.create_sheet('测试-数据源')
        data.append(['ASIN', '品牌'])
        data.append(['B033333333', '真实品牌'])
        book.save(self.source)
        book.close()

    def collect(self, outcomes, *, source=None, name='output', halted=False, selected=None):
        output, cache = self.root/f'{name}.xlsx', self.root/f'{name}-cache'
        cache.mkdir()
        def browser(**kwargs):
            results = []
            for keyword in kwargs['keywords']:
                good = outcomes[keyword]
                item = success(keyword) if good else failure(keyword)
                if good:
                    chart = self.cli.chart_path_for_keyword(cache, 'test', keyword, index=1)
                    chart.write_bytes(self.image.read_bytes())
                item.pop('base64', None)
                results.append(item)
            kwargs['data_output'].write_text(json.dumps({'site': 'US', 'halted': halted, 'results': results}), encoding='utf-8')
            return Mock(returncode=int(halted))
        args = ['--excel', str(source or self.source), '--output', str(output), '--project-dir', str(cache),
                '--prefix', 'test', '--use-existing-browser']
        for keyword in selected or []:
            args.extend(['--keyword', keyword])
        with patch.object(self.cli, 'setup_browser_session', return_value=True), \
             patch.object(self.cli, 'run_screenshot_script', side_effect=browser), \
             patch.object(self.cli, 'retry_failed_amazon_extractions', return_value=0), redirect_stdout(io.StringIO()):
            code = self.cli.main(args)
        return code, output

    def test_partial_workbook_preserves_success_clears_stale_values_and_continues(self):
        before = self.source.read_bytes()
        code, output = self.collect({'bad': False, 'good': True, 'another': True})
        self.assertEqual(code, 0)
        self.assertEqual(self.source.read_bytes(), before)
        report = validate_keyword_research(output, keyword_status=status_path(output))
        self.assertEqual(report.metrics['skipped'], 1)
        self.assertEqual(report.metrics['images'], 2)
        with self.assertRaises(QualityGateError):
            validate_keyword_research(output)
        book = load_workbook(output)
        sheet = book['测试-市场调研']
        row = next(row for row in range(5, 8) if str(sheet.cell(row, 1).value).startswith('bad'))
        self.assertTrue(all(sheet.cell(row, col).value is None for col in range(5, 10)))
        self.assertEqual(sheet['F5'].value, 123)
        book.close()

    def test_all_failed_still_saves_checkpoint_but_threshold_cannot_be_bypassed(self):
        code, output = self.collect({'bad': False, 'good': False, 'another': False}, halted=True)
        self.assertEqual(code, 1)
        self.assertTrue(output.is_file())
        with self.assertRaisesRegex(ValueError, '暂停'):
            read_gaps(output, status_path(output))

    def test_single_word_repair_keeps_other_success_and_unresolved_gap(self):
        _, first = self.collect({'bad': False, 'good': True, 'another': False})
        code, second = self.collect({'bad': True}, source=first, name='repair', selected=['bad'])
        self.assertEqual(code, 0)
        self.assertEqual(set(read_gaps(second, status_path(second))), {'another'})
        self.assertEqual(validate_keyword_research(second, keyword_status=status_path(second)).metrics['images'], 2)

    def test_tampered_checkpoint_or_status_never_permits_gaps(self):
        _, output = self.collect({'bad': False, 'good': True, 'another': True})
        output.write_bytes(output.read_bytes() + b'changed')
        with self.assertRaisesRegex(ValueError, '指纹'):
            validate_keyword_research(output, keyword_status=status_path(output))

    def test_foreign_keyword_cannot_exempt_current_missing_data(self):
        _, output = self.collect({'bad': False, 'good': True, 'another': True})
        record = json.loads(status_path(output).read_text(encoding='utf-8'))
        record['results'][0]['keyword'] = 'other product keyword'
        status_path(output).write_text(json.dumps(record), encoding='utf-8')
        with self.assertRaisesRegex(QualityGateError, '不存在'):
            validate_keyword_research(output, keyword_status=status_path(output))

    def test_unexplained_or_falsely_successful_gap_is_rejected(self):
        _, output = self.collect({'bad': False, 'good': True, 'another': True})
        with self.assertRaisesRegex(ValueError, '没有实际'):
            write_status(output, {'results': [{'keyword': 'bad', 'status': 'failed'}]})
            read_gaps(output, status_path(output))
        write_status(output, {'results': [{**failure(), 'status': 'success'}]})
        with self.assertRaisesRegex(ValueError, '错误标记'):
            read_gaps(output, status_path(output))

    def test_exact_workbook_copy_keeps_gap_evidence(self):
        _, output = self.collect({'bad': False, 'good': True, 'another': True})
        destination = self.root/'published.xlsx'
        destination.write_bytes(output.read_bytes())
        copy_status(output, destination)
        self.assertEqual(set(read_gaps(destination, status_path(destination))), {'bad'})
        destination.write_bytes(destination.read_bytes() + b'changed')
        with self.assertRaisesRegex(ValueError, '发生变化'):
            copy_status(output, destination)

    def test_keyword_entry_preserves_status_when_copying_to_final_output(self):
        _, output = self.collect({'bad': False, 'good': True, 'another': True})
        script = Path(runner.__file__).resolve().parents[2]/'scripts/run_workflow.py'
        spec = importlib.util.spec_from_file_location('keyword_recovery_workflow', script)
        workflow = importlib.util.module_from_spec(spec)
        with patch.dict(os.environ, {'ECOMMERCE_WORKFLOW_SKIP_VENV_REEXEC': '1'}):
            spec.loader.exec_module(workflow)
        final = self.root/'keywords-final.xlsx'
        args = ['run_workflow.py', '--source', str(self.source), '--steps', 'keyword_research',
                '--output-dir', str(self.root/'workflow-cache'), '--final-output', str(final)]
        result = {'current_workbook': output, 'keyword_status': status_path(output)}
        with ExitStack() as stack, redirect_stdout(io.StringIO()):
            stack.enter_context(patch.object(sys, 'argv', args))
            stack.enter_context(patch.object(workflow, 'run_keyword_research_step', return_value=result))
            stack.enter_context(patch.object(workflow, 'workflow_power_hold', return_value=nullcontext()))
            stack.enter_context(patch.object(workflow, 'initialize_monitor'))
            stack.enter_context(patch.object(workflow, 'monitor_event'))
            self.assertEqual(workflow._main(stack), 0)
        self.assertEqual(set(read_gaps(final, status_path(final))), {'bad'})

    def test_recorded_gap_advances_to_next_stage_without_user_intervention(self):
        # 完整调度已有源图片前置阶段，测试也须先验收该真实前置输入。
        book=load_workbook(self.source)
        data=book['测试-数据源']
        data['C1']='图片'
        data.add_image(ExcelImage(str(self.image)),'C2')
        book.save(self.source)
        book.close()
        _, output = self.collect({'bad': False, 'good': True, 'another': True})
        flow = new_run(self.source, self.root/'batch')
        flow.accept('source_images', {'workbook':str(self.source)})
        flow.accept('keyword_research', {'workbook': str(output), 'keyword_status': str(status_path(output))})
        self.assertEqual(flow.next_stage(), 'category_layout')
        self.assertEqual(flow.drive(), 2)
        self.assertEqual(flow.state['status'], 'waiting_ai')
        self.assertIn('bad', flow.state['keyword_gaps'])

    def test_final_scope_remains_strict_after_partial_keyword_stage(self):
        _, output = self.collect({'bad': False, 'good': True, 'another': True})
        flow = new_run(self.source, self.root/'batch', 'keywords')
        flow.accept('keyword_research', {'workbook': str(output), 'keyword_status': str(status_path(output))})
        with self.assertRaises(QualityGateError):
            flow.validate_final(output)


@unittest.skipUnless(os.environ.get('KEYWORD_RECOVERY_BROWSER_TESTS') == '1', '显式启用隔离浏览器恢复测试')
class KeywordRecoveryBrowserTests(unittest.TestCase):
    def test_real_reload_and_drawer_click_recover_without_using_user_browser(self):
        chrome = next((path for path in [Path(os.environ.get('PROGRAMFILES', ''))/'Google/Chrome/Application/chrome.exe',
                                        Path(os.environ.get('PROGRAMFILES(X86)', ''))/'Microsoft/Edge/Application/msedge.exe'] if path.is_file()), None)
        if chrome is None:
            self.skipTest('未找到本机Chrome或Edge')
        requests = []
        with runner.require_sync_playwright()() as playwright:
            browser = playwright.chromium.launch(executable_path=str(chrome), headless=True)
            try:
                page = browser.new_page()
                def respond(route):
                    requests.append(route.request.url)
                    control = '<a onclick="const el=document.getElementById(\'search-trends\');el.style.display=\'block\';el.__vue__={chart:{}}">100</a>' if len(requests) > 1 else ''
                    route.fulfill(content_type='text/html; charset=utf-8', body=f'''<body><div>高级会员 VIP</div>
                        <iframe class="captcha" style="display:none"></iframe><input placeholder="输入关键词">
                        <table><thead><tr><th>关键词</th><th>月搜索量</th></tr></thead>
                        <tbody><tr><td>good</td><td>{control}</td></tr></tbody></table>
                        <div id="search-anlysis-drawer-echarts-trends"><div>关键词：good</div>
                        <div id="search-trends" style="display:none;width:600px;height:200px">趋势图</div></div></body>''')
                page.route('**/*', respond)
                page.goto(runner.SELLERSPRITE_URL)
                def collect(current, keyword=None):
                    runner.open_first_row_monthly_drawer(current, keyword)
                    return success()
                with patch.object(runner, 'search_keyword'), patch.object(runner, 'ensure_sellersprite_site'), \
                     patch.object(runner, 'sleep'), patch.object(runner, 'collect_trend_result', side_effect=collect), \
                     patch.object(runner, 'extract_amazon_result', return_value={'amazonResultStatus': 'success'}), redirect_stdout(io.StringIO()):
                    result = runner.process_keyword(page, {'keyword': 'good'})
                self.assertEqual(len(requests), 2)
                self.assertEqual(result['status'], 'success', result)
                self.assertEqual(result['attempts'], 2)
            finally:
                browser.close()


if __name__ == '__main__':
    unittest.main()
