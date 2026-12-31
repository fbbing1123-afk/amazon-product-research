"""验证缺图检测、原包保护、定点补齐及前置门禁，不请求真实网站。"""
import asyncio
from io import BytesIO
import json
from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch, AsyncMock
from types import SimpleNamespace
from zipfile import ZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.drawing.image import Image as XLImage
from PIL import Image

from shared.source_images import scan_source_images, patch_source_images, validate_source_images, repair_source_images
from shared.research_workflow import new_run, workbook_context


class SourceImageTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        image = BytesIO()
        Image.new('RGB', (80, 60), 'red').save(image, format='PNG')
        self.payload = image.getvalue()
        self.source = self.root/'source.xlsx'
        book = Workbook()
        sheet = book.active
        sheet.title = '商品-数据源'
        sheet.append(['ASIN', '图片', '商品主图', '月销量'])
        sheet.append(['B011111111', None, 'https://m.media-amazon.com/images/I/one.png', 5])
        sheet.append(['B022222222', None, 'https://m.media-amazon.com/images/I/two.png', 7])
        sheet.row_dimensions[2].height = 42
        sheet.column_dimensions['B'].width = 17
        sheet.add_image(XLImage(BytesIO(self.payload)), 'B2')
        market = book.create_sheet('产品-市场调研')
        market['A3'] = 'B011111111'
        competitor = book.create_sheet('产品-竞品分析')
        competitor['A1'] = 'B022222222'
        book.save(self.source)
        book.close()

    def test_missing_then_wps_and_floating_images_are_both_valid(self):
        before = self.source.read_bytes()
        scan, _ = scan_source_images(self.source)
        self.assertEqual(['B3'], [r['cell'] for r in scan['missing']])
        output = self.root/'filled.xlsx'
        patch_source_images(self.source, output, {'B022222222': self.payload})
        self.assertFalse(validate_source_images(output)['missing'])
        self.assertEqual(before, self.source.read_bytes())
        with ZipFile(self.source) as old, ZipFile(output) as new:
            changed = {n for n in old.namelist() if old.read(n) != new.read(n)}
            self.assertEqual({'xl/worksheets/sheet1.xml', '[Content_Types].xml', 'xl/_rels/workbook.xml.rels'}, changed)
        book = load_workbook(output)
        self.assertEqual(42, book.active.row_dimensions[2].height)
        self.assertEqual(17, book.active.column_dimensions['B'].width)
        self.assertEqual(12, sum(book.active.cell(r,4).value for r in (2,3)))
        book.close()
        self.assertEqual(workbook_context(self.source), workbook_context(output))

    def test_broken_dispimg_is_missing_and_replaced_without_hiding_real_data_change(self):
        book = load_workbook(self.source)
        book.active['B3'] = '=_xlfn.DISPIMG("ID_MISSING",1)'
        book.save(self.source)
        book.close()
        self.assertEqual(['B3'], [r['cell'] for r in scan_source_images(self.source)[0]['missing']])
        output = self.root/'filled.xlsx'
        patch_source_images(self.source, output, {'B022222222': self.payload})
        self.assertFalse(validate_source_images(output)['missing'])
        context = workbook_context(output)
        book = load_workbook(output)
        book.active['D3'] = 9
        book.save(self.root/'changed.xlsx')
        book.close()
        self.assertNotEqual(context, workbook_context(self.root/'changed.xlsx'))

    def test_corrupt_floating_image_is_repaired_and_bad_anchor_removed(self):
        with ZipFile(self.source) as archive:
            parts = {n: archive.read(n) for n in archive.namelist()}
        for name in parts:
            if name.startswith('xl/media/'):
                parts[name] = b'not-an-image'
        with ZipFile(self.source, 'w') as archive:
            for name, payload in parts.items():
                archive.writestr(name, payload)
        output = self.root/'fixed.xlsx'
        with patch('warnings.warn'):
            patch_source_images(self.source, output, {'B011111111':self.payload, 'B022222222':self.payload})
            self.assertFalse(validate_source_images(output)['missing'])
        with ZipFile(output) as archive:
            self.assertNotIn(b'<pic>', archive.read('xl/drawings/drawing1.xml'))

    def test_standalone_uk_export_is_detected_and_source_urls_avoid_browser(self):
        book = load_workbook(self.source)
        book.active.title = 'UK'
        book.save(self.source)
        book.close()
        with patch('shared.source_images.download_image', return_value=self.payload) as get:
            result = asyncio.run(repair_source_images(self.source, self.root/'filled.xlsx', self.root/'cache', site='UK'))
        self.assertEqual([], result['remaining'])
        self.assertEqual(1, result['filled'])
        get.assert_called_once()
        self.assertNotIn('browser_error', result)
        with patch('shared.source_images.download_image', side_effect=AssertionError('不应重复下载')):
            again = asyncio.run(repair_source_images(self.source, self.root/'again.xlsx', self.root/'cache', site='UK'))
        self.assertEqual([], again['remaining'])

    def test_duplicate_asin_reuses_existing_image_without_download(self):
        book = load_workbook(self.source)
        book.active['A3'] = 'B011111111'
        book.save(self.source)
        book.close()
        with patch('shared.source_images.download_image', side_effect=AssertionError('不应下载')):
            result = asyncio.run(repair_source_images(self.source, self.root/'filled.xlsx', self.root/'cache'))
        self.assertEqual([], result['remaining'])

    def test_missing_pictures_cannot_bypass_first_stage_and_single_scope_still_works(self):
        flow = new_run(self.source, self.root/'batch')
        self.assertEqual('source_images', flow.next_stage())
        with self.assertRaisesRegex(ValueError, '不能跳过'):
            flow.accept('keyword_research', {'workbook': str(self.source)})
        with self.assertRaisesRegex(ValueError, '未齐全'):
            flow.accept('source_images', {'workbook': flow.state['current_workbook']})
        keywords = new_run(self.source, self.root/'keywords', scope='keywords')
        self.assertEqual('keyword_research', keywords.next_stage())

    def test_partial_result_kept_for_ai_recovery_instead_of_false_success(self):
        with patch('shared.source_images.download_image', side_effect=OSError('下载失败')), \
             patch('shared.browser_runtime.get_cdp_url', side_effect=OSError('浏览器不可用')):
            result = asyncio.run(repair_source_images(self.source, self.root/'partial.xlsx', self.root/'cache', site='UK'))
        self.assertEqual('B022222222', result['remaining'][0]['asin'])
        self.assertTrue((self.root/'partial.xlsx').exists())
        self.assertIn('浏览器不可用', result['browser_error'])
        self.assertEqual(1, len(scan_source_images(self.root/'partial.xlsx')[0]['missing']))

    def test_existing_file_and_non_image_text_are_never_overwritten(self):
        with self.assertRaises(ValueError):
            patch_source_images(self.source, self.source, {})
        book = load_workbook(self.source)
        book.active['B3'] = '用户备注'
        book.save(self.source)
        book.close()
        with self.assertRaisesRegex(ValueError, '不能覆盖'):
            patch_source_images(self.source, self.root/'bad.xlsx', {'B022222222':self.payload})

    def browser_fixture(self):
        page = SimpleNamespace(url='https://www.amazon.co.uk/dp/B022222222')
        context = SimpleNamespace(pages=[], new_page=AsyncMock(return_value=page))
        browser = SimpleNamespace(contexts=[context])
        runtime = SimpleNamespace(chromium=SimpleNamespace(connect_over_cdp=AsyncMock(return_value=browser)))
        manager = AsyncMock()
        manager.__aenter__.return_value = runtime
        return manager, context

    def test_page_fallback_retries_target_site_and_closes_only_created_success(self):
        manager, _ = self.browser_fixture()
        asset_path = self.root/'download.png'
        asset_path.write_bytes(self.payload)
        import hashlib
        asset = {'asin': 'B022222222', 'status': 'ok', 'image_path':str(asset_path),
                 'sha256':hashlib.sha256(self.payload).hexdigest()}
        with patch('shared.source_images.download_image', side_effect=OSError('源网址失败')), \
             patch('shared.browser_runtime.assert_project_browser', side_effect=lambda endpoint: endpoint), \
             patch('playwright.async_api.async_playwright', return_value=manager), \
             patch('shared.browser_tabs.track_task_page', side_effect=lambda page, label: page), \
             patch('shared.browser_tabs.complete_task_page'), \
             patch('shared.browser_tabs.close_completed_task_page_async', new_callable=AsyncMock) as close, \
             patch('shared.amazon_access.goto_amazon_async', new_callable=AsyncMock) as goto, \
             patch('competitor_analysis.collect_product_images.collect_main_image', new_callable=AsyncMock,
                   side_effect=[OSError('首次未加载'), asset]) as collect, \
             patch('competitor_analysis.collect_product_images.validate_asset', return_value=self.payload):
            result = asyncio.run(repair_source_images(self.source, self.root/'filled.xlsx', self.root/'cache', site='UK', cdp='http://127.0.0.1:9223'))
        self.assertEqual([], result['remaining'])
        self.assertEqual(2, collect.await_count)
        self.assertEqual('https://www.amazon.co.uk/dp/B022222222', collect.await_args.kwargs['expected_url'])
        self.assertEqual(2, goto.await_count)
        close.assert_awaited_once()

    def test_three_consecutive_page_failures_return_to_ai_and_preserve_pending_items(self):
        book = load_workbook(self.source)
        for number in range(3, 6):
            book.active.append([f'B0{number:08d}', None, None, number])
        book.save(self.source)
        book.close()
        manager, context = self.browser_fixture()
        with patch('shared.source_images.download_image', side_effect=OSError('源网址失败')), \
             patch('shared.browser_runtime.assert_project_browser', side_effect=lambda endpoint: endpoint), \
             patch('playwright.async_api.async_playwright', return_value=manager), \
             patch('shared.browser_tabs.track_task_page', side_effect=lambda page, label: page), \
             patch('shared.amazon_access.goto_amazon_async', new_callable=AsyncMock), \
             patch('competitor_analysis.collect_product_images.collect_main_image', new_callable=AsyncMock,
                   side_effect=OSError('页面失败')) as collect:
            result = asyncio.run(repair_source_images(self.source, self.root/'partial.xlsx', self.root/'cache', site='UK', cdp='http://127.0.0.1:9223'))
        self.assertEqual(4, len(result['remaining']))
        self.assertEqual(3, context.new_page.await_count)
        self.assertEqual(6, collect.await_count)
        self.assertEqual('pending', result['products']['B000000005']['status'])


if __name__ == '__main__':
    unittest.main()
