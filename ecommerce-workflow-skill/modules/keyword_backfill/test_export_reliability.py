"""离线验证长路径落盘、文件完整性、原导出任务续跑和关键词语境。"""
import io
import json
from contextlib import ExitStack
from pathlib import Path
from types import SimpleNamespace
import tempfile
import unittest
from unittest.mock import Mock, patch

from openpyxl import Workbook, load_workbook
from keyword_backfill.seller_sprite_keyword_tool import (
    contextual_keyword_translation, download_export_file, find_matching_download_url,
    read_export_task, run_browser_flow, save_export_task,
)
from shared.paths import filesystem_path


class ExportReliabilityTests(unittest.TestCase):
    def setUp(self):
        self.directory = tempfile.TemporaryDirectory()
        self.addCleanup(self.directory.cleanup)
        self.root = Path(self.directory.name)
        book = Workbook()
        book.active.append(['关键词', '关键词翻译', '相关产品', '月搜索量'])
        book.active.append(['litter box shield', '垃圾箱盾牌', 10, 100])
        buffer = io.BytesIO()
        book.save(buffer)
        book.close()
        self.payload = buffer.getvalue()
        self.url = 'https://example.test/ExpandKeywords-US-B0FT2HXPQ5-batch%281%29-202612-123456.xlsx'

    def request(self, payload=None):
        response = Mock(ok=True, status=200, body=Mock(return_value=self.payload if payload is None else payload))
        return Mock(get=Mock(return_value=response)), response

    def test_long_unicode_directory_preserves_original_filename_and_valid_workbook(self):
        folder = self.root / ('项目批次缓存' * 9) / ('关键词处理目录' * 9) / ('下载输出文件' * 9)
        request, response = self.request()
        output = download_export_file(self.url, folder, request_context=request)
        self.addCleanup(output.unlink, missing_ok=True)
        self.assertGreater(len(str(output)), 260)
        self.assertEqual(output.name, 'ExpandKeywords-US-B0FT2HXPQ5-batch(1)-202612-123456.xlsx')
        self.assertEqual(output.read_bytes(), self.payload)
        book = load_workbook(output, read_only=True)
        try:
            self.assertEqual(book.active['A2'].value, 'litter box shield')
        finally:
            book.close()
        self.assertFalse(list(filesystem_path(folder).glob('*.part')))
        response.dispose.assert_called_once()

    def test_invalid_or_failed_response_does_not_publish_excel(self):
        for payload, ok in [(b'', True), (b'<html>login</html>', True), (self.payload, False)]:
            with self.subTest(payload=payload[:10], ok=ok):
                request, response = self.request(payload)
                response.ok = ok
                with self.assertRaises(Exception):
                    download_export_file(self.url, self.root / 'out', request_context=request)
                self.assertEqual(list((self.root / 'out').iterdir()), [])
                response.dispose.assert_called_once()

    def test_existing_file_is_preserved(self):
        request, _ = self.request()
        output = download_export_file(self.url, self.root, request_context=request)
        with self.assertRaises(FileExistsError):
            download_export_file(self.url, self.root, request_context=request)
        self.assertEqual(output.read_bytes(), self.payload)
        request.get.assert_called_once()

    def test_failed_save_reuses_same_export_without_resubmitting(self):
        source, saved = self.root/'input.xlsx', self.root/'result.xlsx'
        source.write_bytes(self.payload)
        saved.write_bytes(self.payload)
        config = {'download_dir': str(self.root/'downloads'), 'template_path': str(source),
                  'expand_keywords_url': 'https://www.sellersprite.com/v2/keyword-miner',
                  'my_exports_url': 'https://www.sellersprite.com/v2/export-log',
                  'browser': {'debugger_address': 'http://127.0.0.1:9999'}}
        page = Mock(url=config['my_exports_url'])
        context = Mock(pages=[page])
        browser = Mock(contexts=[context])
        manager = Mock()
        manager.__enter__ = Mock(return_value=Mock(chromium=Mock(connect_over_cdp=Mock(return_value=browser))))
        manager.__exit__ = Mock(return_value=False)
        def submit(*args):
            task_path, task = args[-2:]
            save_export_task(task_path, {**task, 'status':'submitted'})
        with ExitStack() as stack:
            stack.enter_context(patch('playwright.sync_api.sync_playwright', return_value=manager))
            module = 'keyword_backfill.seller_sprite_keyword_tool.'
            for name in ['assert_project_browser', 'ensure_sellersprite_logged_in',
                         'navigate_sellersprite_exports', 'complete_task_page', 'close_completed_task_page']:
                stack.enter_context(patch(module+name))
            stack.enter_context(patch(module+'sellersprite_ready', return_value=True))
            stack.enter_context(patch(module+'export_names_on_page', return_value=['old-export']))
            submit_mock = stack.enter_context(patch(module+'submit_keyword_export', side_effect=submit))
            wait = stack.enter_context(patch(module+'wait_for_export_ready_playwright', return_value=self.url))
            download = stack.enter_context(patch(module+'download_export_file', side_effect=[OSError('落盘中断'), saved]))
            with self.assertRaises(OSError):
                run_browser_flow(config, SimpleNamespace(asins=['B0FT2HXPQ5']))
            self.assertEqual(run_browser_flow(config, SimpleNamespace(asins=['B0FT2HXPQ5'])), saved)
            self.assertEqual(run_browser_flow(config, SimpleNamespace(asins=['B0FT2HXPQ5'])), saved)
            submit_mock.assert_called_once()
            wait.assert_called_once()
            self.assertEqual(download.call_count, 2)
            self.assertTrue((self.root/'downloads/export-task.json').is_file())
            self.assertFalse((self.root/'export-task.json').exists())

    def test_foreign_input_checkpoint_is_rejected(self):
        checkpoint = self.root/'task.json'
        save_export_task(checkpoint, {'site':'US','asins':['B0FT2HXPQ5'],'input_sha256':'first'})
        with self.assertRaisesRegex(ValueError,'其它输入'):
            read_export_task(checkpoint, {'site':'US','asins':['B0FT2HXPQ5'],'input_sha256':'changed'})

    def test_litter_box_translation_and_unrelated_terms(self):
        examples = {
            'litter box enclosure':'猫砂盆围挡/柜体', 'cat litter box enclosure':'猫砂盆围挡/柜体',
            'litter box cover':'猫砂盆罩', 'litter box shield':'猫砂盆挡尿板',
            'litter box splash guard':'猫砂盆防溅挡板', 'cat litter box splash guard':'猫砂盆防溅挡板',
            'litter box wall protector':'猫砂盆墙面防护板', 'litter box guard':'猫砂盆围挡',
        }
        for keyword, expected in examples.items():
            self.assertEqual(contextual_keyword_translation(keyword,'垃圾箱盾牌'), expected)
        self.assertEqual(contextual_keyword_translation('large litter box mat','大型垃圾箱垫'), '大型猫砂盆垫')
        self.assertEqual(contextual_keyword_translation('trash can cover','垃圾箱盖'), '垃圾箱盖')


if __name__ == '__main__':
    unittest.main()
