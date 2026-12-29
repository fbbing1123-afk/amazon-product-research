"""隔离页面验证新版下载链接，同时排除其它导出任务。"""
import re
import unittest
from playwright.sync_api import sync_playwright
from keyword_backfill.seller_sprite_keyword_tool import find_matching_download_url


class ExportDownloadTests(unittest.TestCase):
    def test_plain_anchor_keeps_exact_export_identity(self):
        with sync_playwright() as runtime:
            browser = runtime.chromium.launch(channel='chrome', headless=True)
            try:
                page = browser.new_page()
                pattern = re.compile(r'ExpandKeywords-US-B0FK9SB5KR-batch\(5\)-202612-136264')
                url = 'https://example.com/ExpandKeywords-US-B0FK9SB5KR-batch%285%29-202612-136264.xlsx'
                page.set_content('<a href="https://example.com/other-task.xlsx">下载</a>'
                                 f'<a href="{url}">下载</a>')
                self.assertEqual(url, find_matching_download_url(page, pattern))
                page.set_content('<a href="https://example.com/other-task.xlsx">下载</a>')
                self.assertIsNone(find_matching_download_url(page, pattern))
                recent = url.replace('136264','136265')
                page.set_content(f'<a href="{url}">旧任务下载</a><a href="{recent}">本批下载</a>')
                prefix = re.compile(r'ExpandKeywords-US-B0FK9SB5KR-batch\(5\)-')
                self.assertEqual(recent,find_matching_download_url(page,prefix,excluded_exports=[
                    'expandkeywords-us-b0fk9sb5kr-batch(5)-202612-136264']))
            finally:
                browser.close()


if __name__ == '__main__':
    unittest.main()
