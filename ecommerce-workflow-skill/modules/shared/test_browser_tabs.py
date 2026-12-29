"""验证任务标签归属、完成后关闭，以及失败、下载和用户原有页的保留。"""
import base64
from contextlib import ExitStack
from io import BytesIO
import json
from pathlib import Path
import tempfile
from types import SimpleNamespace
import unittest
from unittest.mock import AsyncMock, Mock, patch
from zipfile import ZipFile, BadZipFile

from PIL import Image
from openpyxl import Workbook
from shared import browser_tabs as tabs
from keyword_trends import sellersprite_playwright_runner as runner
from product_research.scripts import capture_sellersprite_report_charts as reports
from keyword_backfill import seller_sprite_keyword_tool as keywords


class TaskTabTests(unittest.TestCase):
    def setUp(self):
        tabs._TASK_PAGES.clear()

    def page(self, url='https://www.amazon.com/dp/B012345678'):
        return Mock(url=url, is_closed=Mock(return_value=False))

    def test_existing_user_page_is_never_owned_by_completion(self):
        page = self.page()
        tabs.complete_task_page(page)
        self.assertFalse(tabs.close_completed_task_page(page))
        page.close.assert_not_called()

    def test_unfinished_page_remains_open(self):
        page = tabs.track_task_page(self.page(), '等待导出')
        self.assertFalse(tabs.close_completed_task_page(page))
        page.close.assert_not_called()

    def test_completed_page_closes_once(self):
        page = tabs.track_task_page(self.page(), '已保存')
        tabs.complete_task_page(page)
        self.assertTrue(tabs.close_completed_task_page(page))
        self.assertFalse(tabs.close_completed_task_page(page))
        page.close.assert_called_once_with(run_before_unload=False)

    def test_login_and_verification_reset_stale_completion(self):
        for url in ('https://www.amazon.com/checkpoint/continue', 'https://www.amazon.com/ap/signin',
                    'https://www.sellersprite.com/w/user/login'):
            page = tabs.track_task_page(self.page(url), '旧完成标记')
            tabs.complete_task_page(page)
            self.assertFalse(tabs.close_completed_task_page(page))
            page.url = 'https://www.amazon.com/dp/B012345678'
            self.assertFalse(tabs.close_completed_task_page(page))
            page.close.assert_not_called()

    def test_close_error_keeps_page_without_repeating(self):
        page = tabs.track_task_page(self.page(), '已保存')
        page.close.side_effect = RuntimeError('关闭失败')
        tabs.complete_task_page(page)
        self.assertFalse(tabs.close_completed_task_page(page))
        self.assertFalse(tabs.close_completed_task_page(page))
        page.close.assert_called_once()

    def test_legacy_cleanup_does_not_scan_domains_or_open_a_page(self):
        user = self.page()
        done = tabs.track_task_page(self.page(), '已完成')
        active = tabs.track_task_page(self.page(), '未完成下载')
        tabs.complete_task_page(done)
        with patch.object(runner, 'require_sync_playwright') as connect:
            self.assertEqual(runner.cleanup_browser_tabs(Path('.'), close_amazon_tabs=True), 1)
        connect.assert_not_called()
        user.close.assert_not_called()
        active.close.assert_not_called()

    def test_keyword_connection_does_not_reuse_unrelated_user_page(self):
        user = self.page('https://detail.1688.com/offer/123.html')
        task = self.page('about:blank')
        context = Mock(pages=[user], new_page=Mock(return_value=task))
        browser = Mock(contexts=[context])
        runtime = Mock(chromium=Mock(connect_over_cdp=Mock(return_value=browser)))
        with patch.object(runner, 'assert_project_browser', side_effect=lambda endpoint: endpoint):
            _, _, selected = runner.connect_cdp(runtime, 9223)
        self.assertIs(selected, task)
        tabs.complete_task_page(task)
        runner.disconnect_browser(browser)
        task.close.assert_called_once()
        user.close.assert_not_called()
        browser.close.assert_not_called()

    def test_existing_keyword_page_is_reused_and_preserved(self):
        user = self.page(runner.SELLERSPRITE_URL)
        context = Mock(pages=[user])
        runtime = Mock(chromium=Mock(connect_over_cdp=Mock(return_value=Mock(contexts=[context]))))
        with patch.object(runner, 'sellersprite_ready', return_value=True), \
             patch.object(runner, 'assert_project_browser', side_effect=lambda endpoint: endpoint):
            browser, _, selected = runner.connect_cdp(runtime, 9223)
        self.assertIs(selected, user)
        context.new_page.assert_not_called()
        tabs.complete_task_page(user)
        runner.disconnect_browser(browser)
        user.close.assert_not_called()

    def test_isolated_chrome_keeps_user_and_pending_pages(self):
        from playwright.sync_api import sync_playwright
        with sync_playwright() as runtime:
            browser = runtime.chromium.launch(channel='chrome', headless=True)
            try:
                context = browser.new_context()
                context.route('**/*', lambda route: route.fulfill(content_type='text/html', body='<body>fixture</body>'))
                user = context.new_page()
                done = tabs.track_task_page(context.new_page(), '已完成模拟任务')
                pending = tabs.track_task_page(context.new_page(), '需要验证')
                done.goto('https://www.amazon.com/dp/B012345678')
                pending.goto('https://www.amazon.com/checkpoint/continue')
                tabs.complete_task_page(done)
                self.assertEqual(tabs.close_completed_task_pages(), 1)
                self.assertTrue(done.is_closed())
                self.assertFalse(user.is_closed())
                self.assertFalse(pending.is_closed())
                self.assertEqual(len(context.pages), 2)
            finally:
                browser.close()


class AsyncTaskTabTests(unittest.IsolatedAsyncioTestCase):
    def setUp(self):
        tabs._TASK_PAGES.clear()

    async def test_async_completion_and_pending_download(self):
        page = Mock(url='https://www.amazon.com/dp/B012345678', is_closed=Mock(return_value=False), close=AsyncMock())
        tabs.track_task_page(page, '评论下载')
        self.assertFalse(await tabs.close_completed_task_page_async(page))
        page.close.assert_not_awaited()
        tabs.complete_task_page(page)
        self.assertTrue(await tabs.close_completed_task_page_async(page))
        page.close.assert_awaited_once()

    async def test_report_success_closes_only_its_new_page_after_manifest_saved(self):
        await self.report_case(existing=False)

    async def test_report_reused_page_is_preserved(self):
        await self.report_case(existing=True)

    async def test_report_failure_preserves_page_and_partial_evidence(self):
        await self.report_case(existing=False, fail=True)

    async def report_case(self, *, existing, fail=False):
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            url = 'https://www.sellersprite.com/v3/custom-market-research/1/2'
            canvas = Mock(count=AsyncMock(return_value=1), evaluate=AsyncMock(),
                          bounding_box=AsyncMock(return_value={'x':0,'y':0,'width':120,'height':100}))
            section = Mock(inner_text=AsyncMock(return_value='样本商品数: 5'), locator=Mock(return_value=canvas))
            heading = Mock(wait_for=AsyncMock(), locator=Mock(return_value=section))
            locator = Mock(filter=Mock(return_value=heading))
            page = Mock(url=url, is_closed=Mock(return_value=False), goto=AsyncMock(),
                        locator=Mock(return_value=locator), wait_for_timeout=AsyncMock(),
                        evaluate=AsyncMock(return_value={'x':0,'y':0}), close=AsyncMock())
            image = Image.new('RGB', (120,100), 'white')
            for x in range(60):
                for y in range(100): image.putpixel((x,y),(0,0,0))
            buffer = BytesIO()
            image.save(buffer, format='PNG')
            shot = {'data':base64.b64encode(buffer.getvalue()).decode()}
            session = Mock(send=AsyncMock(side_effect=[shot, RuntimeError('模拟截图失败')] if fail else [shot]*3), detach=AsyncMock())
            context = Mock(pages=[page] if existing else [], new_page=AsyncMock(return_value=page),
                           new_cdp_session=AsyncMock(return_value=session))
            browser = Mock(contexts=[context])
            manager = AsyncMock()
            manager.__aenter__.return_value = Mock(chromium=Mock(connect_over_cdp=AsyncMock(return_value=browser)))
            def closing(**kwargs):
                # 实际关闭发生时，三张图片和完整清单都必须已经落盘。
                manifest = json.loads((root/'manifest.json').read_text(encoding='utf-8'))
                self.assertEqual(len(manifest['charts']), 3)
                self.assertTrue(all(Path(c['image']).is_file() for c in manifest['charts'].values()))
            page.close.side_effect = closing
            args = SimpleNamespace(report_url=url, output_dir=root, loaded_count=5, cdp='fixture')
            with patch.object(reports, 'async_playwright', return_value=manager), \
                 patch.object(reports, 'assert_project_browser', side_effect=lambda endpoint: endpoint):
                if fail:
                    with self.assertRaisesRegex(RuntimeError, '模拟截图失败'):
                        await reports.capture(args)
                else:
                    self.assertEqual(len((await reports.capture(args))['charts']), 3)
            self.assertEqual(page.close.await_count, 0 if existing or fail else 1)
            session.detach.assert_awaited_once()
            browser.close.assert_not_called()
            if fail:
                self.assertEqual(len(json.loads((root/'manifest.json').read_text(encoding='utf-8'))['charts']), 1)


class KeywordExportTabTests(unittest.TestCase):
    def setUp(self):
        tabs._TASK_PAGES.clear()

    def test_export_complete_closes_own_page_after_xlsx_validation(self):
        self.export_case(existing=False)

    def test_export_complete_keeps_existing_user_page(self):
        self.export_case(existing=True)

    def test_invalid_export_keeps_own_page_for_diagnosis(self):
        self.export_case(existing=False, corrupt=True)

    def export_case(self, *, existing, corrupt=False):
        with tempfile.TemporaryDirectory() as folder, ExitStack() as stack:
            root = Path(folder)
            exported = root/'export.xlsx'
            template = root/'input.xlsx'
            template.write_bytes(b'fixture-template-fingerprint')
            if corrupt:
                exported.write_bytes(b'not an xlsx')
            else:
                book = Workbook()
                book.active.append(['关键词'])
                book.active.append(['fixture'])
                book.save(exported)
                book.close()
            control = Mock()
            control.count.return_value = 3
            control.first = control.last = control
            control.nth.return_value = control
            control.inner_text.return_value = '导出完成'
            page = Mock(url='https://www.sellersprite.com/v3/extend/keywords', is_closed=Mock(return_value=False))
            page.locator.return_value = control
            page.get_by_text.return_value = control
            def close(**kwargs):
                with ZipFile(exported) as archive:
                    self.assertIsNone(archive.testzip())
            page.close.side_effect = close
            context = Mock(pages=[page] if existing else [], new_page=Mock(return_value=page))
            browser = Mock(contexts=[context])
            runtime = Mock(chromium=Mock(connect_over_cdp=Mock(return_value=browser)))
            manager = Mock(__enter__=Mock(return_value=runtime), __exit__=Mock(return_value=False))
            stack.enter_context(patch('playwright.sync_api.sync_playwright', return_value=manager))
            stack.enter_context(patch.object(keywords, 'assert_project_browser', side_effect=lambda endpoint: endpoint))
            for name, value in {'sellersprite_ready':True, 'restore_storage_state':None,
                                'ensure_sellersprite_logged_in':None, 'navigate_sellersprite_tool':None,
                                'ensure_sellersprite_site':{'site':'US','status':'matched'},
                                'dismiss_sellersprite_promotions':False, 'wait_for_keyword_results_ready':1,
                                'wait_for_enabled_locator':None, 'navigate_sellersprite_exports':None,
                                'wait_for_export_ready_playwright':'https://www.sellersprite.com/ExpandKeywords-US-B012345678-batch(1)-202612-123456.xlsx',
                                'download_export_file':exported}.items():
                stack.enter_context(patch.object(keywords, name, return_value=value))
            config = {'browser': {'debugger_address': 'http://fixture:9223'}, 'template_path':str(template),
                      'expand_keywords_url':'https://www.sellersprite.com/v3/extend/keywords',
                      'my_exports_url':'https://www.sellersprite.com/v3/my-exports', 'download_dir':str(root)}
            if corrupt:
                with self.assertRaises(BadZipFile):
                    keywords.run_browser_flow(config, SimpleNamespace(asins=['B012345678']))
            else:
                self.assertEqual(keywords.run_browser_flow(config, SimpleNamespace(asins=['B012345678'])), exported)
            self.assertEqual(page.close.call_count, 0 if existing or corrupt else 1)
            browser.close.assert_not_called()


if __name__ == '__main__':
    unittest.main()
