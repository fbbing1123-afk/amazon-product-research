"""使用临时批次验证关键词命名、筛选页合并和无损补交。"""
from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Side, Border
from openpyxl.drawing.image import Image as SheetImage
from PIL import Image
from shared.screened_sheet import append_screened_sheet, SCREENED_SHEET, FIELDS
from shared.asin_collection_links import source_sheet
from shared.excel_inspect import find_source_sheet

from shared.report_delivery import report_name, publish, digest, screened_source
from shared.research_workflow import Workflow, new_run, write_json


class ReportDeliveryTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)
        self.run = self.root / 'run'
        self.run.mkdir()
        self.out = self.root / '交付'
        self.report = self.run / 'prepared.xlsx'
        book = Workbook()
        book.active.title = '商品-市场调研'
        book.active['A3'] = 'B011111111'
        sheet = book.create_sheet('关键词导出')
        sheet.append(['反查结果'])
        sheet.append(['月搜索量', '关键词翻译', '相关产品数', '关键词'])
        sheet.append([90000, '搜索更多', 3, 'search'])
        sheet.append([1000, '第一行', 10, 'first'])
        sheet.append(['71,811', '砧板套装', '10', 'cutting board set'])
        sheet.append([71811, '并列下一行', 10, 'tie'])
        book.save(self.report)
        book.close()
        self.cleaned = self.run / 'AI自动筛选数据源.xlsx'
        source = Workbook()
        sheet = source.active
        sheet.append(['ASIN', '图片', '单价', *FIELDS])
        sheet.append(['B022222222', None, 123, '不确定保留', '用途相似', '五点'])
        sheet['A2'].hyperlink = 'https://www.amazon.com/dp/B022222222'
        sheet['A2'].border = Border(left=Side(style='thick'))
        sheet['C2'].number_format = '"JPY"0.00'
        sheet.column_dimensions['A'].width = 25
        sheet.row_dimensions[2].height = 60
        image = self.root / 'photo.png'
        Image.new('RGB', (50, 50), 'blue').save(image)
        sheet.add_image(SheetImage(str(image)), 'B2')
        source.create_sheet('Note')
        source.save(self.cleaned)
        source.close()
        self.selection = dict(site='JP', cleaned_source=str(self.cleaned), cleaned_source_hash=digest(self.cleaned),
                              workbook=str(self.report))
        write_json(self.run/'selection.json', self.selection)
        self.state = dict(source=str(self.report), context={'site': 'JP'}, current_workbook=str(self.report),
                          stages={'final': dict(files={str(self.report): digest(self.report)}, status='succeeded',
                                                finished_at='2026-12-31T14:20:00')})

    def merge(self):
        path = append_screened_sheet(self.report, self.cleaned, self.run / 'combined.xlsx')
        self.state.update(current_workbook=str(path))
        self.state['stages']['final']['files'] = {str(path): digest(path)}
        return path

    def test_missing_or_wrong_screened_sheet_blocks_delivery(self):
        with self.assertRaisesRegex(ValueError, '筛选'):
            publish(self.state, self.run, self.out)
        path = self.merge()
        book = load_workbook(path)
        book[SCREENED_SHEET]['A2'] = 'B099999999'
        book.save(path)
        book.close()
        self.state['stages']['final']['files'][str(path)] = digest(path)
        with self.assertRaisesRegex(ValueError, '筛选'):
            publish(self.state, self.run, self.out)
        self.assertFalse(self.out.exists())

    def test_old_delivery_rebuilds_only_final_once(self):
        from shared.test_display_check import fake_render, feedback
        flow = new_run(self.report, self.run, 'keywords', site='JP')
        flow.state['delivery_dir'] = str(self.out)
        with patch('shared.quality_gates.validate_keyword_research'), patch(
                'shared.display_check.render', side_effect=fake_render):
            flow.accept('keyword_research', {'workbook': str(self.report)})
            flow.state.pop('screened_source')
            flow.state['stages']['final'].update(self.state['stages']['final'])
            flow.state.update(status='completed_scope', delivery={
                'workbook': str(self.report), 'cleaned_source': str(self.cleaned),
                'hashes': {str(k): digest(v) for k, v in [('workbook', self.report), ('cleaned_source', self.cleaned)]}})
            self.assertEqual(flow.drive(), 2)
            self.assertEqual(flow.drive(display_review=feedback(flow.state['display_check'])), 0)
            self.assertEqual(flow.drive(), 0)
        self.assertEqual(len(flow.state['stages']['final']['attempts']), 1)
        self.assertEqual(flow.state['delivery']['screened_sheet'], SCREENED_SHEET)
        self.assertEqual(len(list(self.out.iterdir())), 1)

    def test_rank_date_site_and_sheet(self):
        self.merge()
        result = publish(self.state, self.run, self.out)
        self.assertEqual('砧板套装-JP-261231.xlsx', Path(result['workbook']).name)
        self.assertNotIn('cleaned_source', result)
        self.assertEqual(result['screened_sheet'], SCREENED_SHEET)
        book = load_workbook(result['workbook'])
        self.assertNotIn('Note', book.sheetnames)
        sheet = book[SCREENED_SHEET]
        self.assertEqual(sheet['A2'].border.left.style, 'thick')
        self.assertEqual(sheet['C2'].number_format, '"JPY"0.00')
        self.assertEqual(sheet.column_dimensions['A'].width, 25)
        self.assertEqual(sheet.row_dimensions[2].height, 60)
        self.assertEqual(sheet['A2'].hyperlink.target, 'https://www.amazon.com/dp/B022222222')
        self.assertTrue(sheet['E2'].alignment.wrap_text)
        self.assertEqual(len(sheet._images), 1)
        product = book.create_sheet('商品-数据源')
        self.assertIs(source_sheet(book), product)
        self.assertIs(find_source_sheet(book), product)
        book.close()
        self.assertEqual('cutting board set', result['keyword']['keyword'])
        self.assertEqual(result, publish(self.state, self.run, self.out))
        self.assertEqual(len(list(self.out.iterdir())), 1)

    def test_existing_edited_copy_is_never_overwritten(self):
        path = self.merge()
        first = publish(self.state, self.run, self.out)
        original = Path(first['workbook'])
        original.write_bytes(b'edited')
        second = publish(self.state, self.run, self.out)
        self.assertEqual(b'edited', original.read_bytes())
        self.assertEqual('砧板套装-JP-261231-2', second['stem'])
        self.assertEqual(path.read_bytes(), Path(second['workbook']).read_bytes())

    def test_unbound_screening_is_not_silently_omitted(self):
        write_json(self.run/'selection.json', {'site': 'JP'})
        with self.assertRaisesRegex(ValueError, '筛选副本'):
            publish(self.state, self.run, self.out)
        self.assertFalse(self.out.exists())

    def test_no_screening_does_not_attach_other_files(self):
        self.state['screened_source'] = None
        result = publish(self.state, self.run, self.out)
        self.assertNotIn('cleaned_source', result)
        self.assertEqual(len(list(self.out.iterdir())), 1)

    def test_source_tamper_or_site_mismatch_stops_delivery(self):
        with self.assertRaises(ValueError):
            screened_source(self.run, self.report, 'US')
        self.cleaned.write_bytes(b'changed')
        with self.assertRaises(ValueError):
            publish(self.state, self.run, self.out)
        self.assertFalse(self.out.exists())

    def test_missing_translation_keeps_winner_and_supports_correction(self):
        book = Workbook()
        sheet = book.active
        sheet.title = '关键词导出'
        sheet.append(['关键词', '相关产品', '翻译'])
        sheet.append(['winner', 8, None])
        sheet.append(['other', 5, '其他'])
        book.save(self.report)
        with self.assertRaisesRegex(ValueError, 'winner'):
            report_name(self.report, 'US', '2026-12-31')
        name, choice = report_name(self.report, 'US', '2026-12-31', '切割/刀片')
        self.assertEqual('切割-刀片-US-261231', name)
        self.assertEqual('winner', choice['keyword'])
        book.create_sheet('商品-市场调研')['A5'] = 'winner\n(切割刀片)'
        book.save(self.report)
        book.close()
        self.assertEqual(report_name(self.report, 'US', '2026-12-31')[0], '切割刀片-US-261231')

    def test_resume_repairs_only_delivery_after_source_restored(self):
        flow = new_run(self.report, self.run, 'keywords', site='JP')
        flow.state['delivery_dir'] = str(self.out)
        with patch('shared.quality_gates.validate_keyword_research'):
            flow.accept('keyword_research', {'workbook': str(self.report)})
            saved = self.cleaned.read_bytes()
            from shared.test_display_check import fake_render, feedback
            with patch('shared.display_check.render', side_effect=fake_render):
                self.assertEqual(2, flow.drive())
            self.cleaned.unlink()
            with self.assertRaisesRegex(ValueError, '筛选副本'):
                flow.drive(display_review=feedback(flow.state['display_check']))
        self.assertEqual(flow.state['status'], 'delivery_failed')
        self.assertFalse(self.out.exists())
        self.cleaned.write_bytes(saved)
        with patch('shared.cell_image_embedding.embed_final_images', side_effect=AssertionError('不应重新嵌图')):
            self.assertEqual(Workflow(self.run).drive(), 0)
            delivery = Workflow(self.run).state['delivery']
            Path(delivery['workbook']).unlink()
            self.assertEqual(Workflow(self.run).drive(), 0)
        self.assertEqual(digest(delivery['workbook']), delivery['hashes']['workbook'])
        self.assertEqual(self.cleaned.read_bytes(), saved)
        book = load_workbook(delivery['workbook'])
        self.assertIn('DISPIMG', book[SCREENED_SHEET]['B2'].value)
        book.close()
        self.assertEqual(len(list(self.out.iterdir())), 1)
