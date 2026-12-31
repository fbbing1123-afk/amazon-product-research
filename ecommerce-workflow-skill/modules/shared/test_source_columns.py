"""核验列调整后的业务读取、图片与格式，以及本批指纹和恢复行为。"""
from io import BytesIO
from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch
from zipfile import ZipFile
from xml.dom import minidom

from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.comments import Comment
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.filters import FilterColumn, Filters
from openpyxl.worksheet.table import Table
from openpyxl.workbook.defined_name import DefinedName
from PIL import Image

from market_analysis.excel_market_report import compute_metrics, read_rows
from review_research.user_review_source import product_families
from shared.asin_collection_links import collection_from_workbook
from shared.brand_selection import select_top_brand_asins
from shared.research_workflow import new_run, workbook_context
from shared.source_columns import column_order, normalize_source_columns, _formula
from shared.source_images import patch_source_images, scan_source_images
from shared import cell_image_embedding as xml


class SourceColumnTests(unittest.TestCase):
    def setUp(self):
        self.temporary = tempfile.TemporaryDirectory()
        self.addCleanup(self.temporary.cleanup)
        self.root = Path(self.temporary.name)
        self.source = self.root/'source.xlsx'
        self.output = self.root/'ordered.xlsx'
        buffer = BytesIO()
        Image.new('RGB', (80, 60), 'orange').save(buffer, format='PNG')
        self.image = buffer.getvalue()
        book = Workbook()
        sheet = book.active
        sheet.title = '产品-数据源'
        sheet.append(['#', '图片', 'ASIN', '品牌', '父ASIN', '商品详情页链接', '月销量',
                      '月销售额(¥)', '价格(¥)', '上架时间', '子体销量', 'Prime价格(¥)', '评分数', '评分', '商品标题'])
        sheet.append([1, None, 'B011111111', 'Generic', 'B099999999', '商品一', 0, 0, 1500,
                      '2026-01-02', 3, 1400, 10, 4.2, '宠物用品'])
        sheet.append([2, None, 'B022222222', '真实品牌', 'B088888888', '商品二', 9, 18000, 2000,
                      None, None, None, 3, 4.8, '宠物用品大号'])
        for row in (2, 3):
            sheet.cell(row, 6).hyperlink = f'https://www.amazon.co.jp/dp/{sheet.cell(row, 3).value}'
            sheet.row_dimensions[row].height = 60
        for col in range(1, 16):
            cell = sheet.cell(2, col)
            cell.font = Font(name='宋体', color='FF880000')
            cell.fill = PatternFill('solid', fgColor=f'FF{col:02X}EEEE')
            cell.border = Border(bottom=Side(style='thin', color='FF000000'))
            cell.number_format = '0.00' if col in (8, 9) else 'General'
            sheet.column_dimensions[cell.column_letter].width = 12 + col
        sheet.auto_filter.ref = 'A1:O3'
        sheet.auto_filter.filterColumn.append(FilterColumn(colId=6, filters=Filters(filter=['0', '9'])))
        sheet.auto_filter.add_sort_condition('G2:G3')
        sheet['F2'].comment = Comment('商品链接备注', '测试')
        market = book.create_sheet('产品-市场调研')
        market['A3'] = 'B011111111'
        competitor = book.create_sheet('产品-竞品分析')
        competitor['A1'] = '4. 竞品分析-JP：B011111111/B022222222'
        review = book.create_sheet('评价数据源')
        review.append(['ASIN', '月销量', '评论内容'])
        review.append(['B011111111', 8, '评论原字段保持'])
        book.save(self.source)
        book.close()

    def ordered(self):
        return normalize_source_columns(self.source, self.output)

    def test_headers_match_by_name_keep_currency_and_relative_order(self):
        labels = ['#', 'ASIN', '子体销量', '价格 （ EUR ）', '品牌', '月销售额（EUR）', '上架时间', ' 月销量 ', 'Prime价格']
        order = column_order(labels)
        self.assertEqual([labels[i-1] for i in order],
                         ['#', 'ASIN', ' 月销量 ', '月销售额（EUR）', '价格 （ EUR ）', '上架时间', '子体销量', '品牌', 'Prime价格'])
        self.assertEqual(column_order(['ASIN', '月销量', '品牌']), [1, 2, 3])
        with self.assertRaisesRegex(ValueError, '多个价格'):
            column_order(['ASIN', '价格($)', '价格(¥)'])

    def test_whole_cells_styles_links_widths_filters_comments_and_review_sheet(self):
        before = self.source.read_bytes()
        self.assertTrue(self.ordered()['changed'])
        old, new = load_workbook(self.source, rich_text=True), load_workbook(self.output, rich_text=True)
        try:
            source, result = old.active, new.active
            self.assertEqual([c.value for c in result[1]][:7],
                             ['#', '图片', 'ASIN', '月销量', '月销售额(¥)', '价格(¥)', '上架时间'])
            positions = {c.value: c.column for c in result[1]}
            for cell in source[1]:
                col = positions[cell.value]
                for row in (1, 2, 3):
                    self.assertEqual(source.cell(row, cell.column).value, result.cell(row, col).value)
                    self.assertEqual(source.cell(row, cell.column)._style, result.cell(row, col)._style)
                self.assertEqual(source.column_dimensions[cell.column_letter].width,
                                 result.column_dimensions[result.cell(1, col).column_letter].width)
            self.assertEqual(result['J2'].hyperlink.target, source['F2'].hyperlink.target)
            self.assertEqual(result['J2'].hyperlink.ref, 'J2')
            self.assertEqual(result['J2'].comment.text, '商品链接备注')
            self.assertEqual(result.row_dimensions[2].height, 60)
            self.assertEqual(result.auto_filter.filterColumn[0].colId, 3)
            self.assertEqual(result.auto_filter.sortState.sortCondition[0].ref, 'D2:D3')
            self.assertEqual(new['评价数据源']['B2'].value, 8)
        finally:
            old.close()
            new.close()
        self.assertEqual(before, self.source.read_bytes())
        with ZipFile(self.source) as old, ZipFile(self.output) as new:
            for part in old.namelist():
                if part not in {'xl/worksheets/sheet1.xml', 'xl/comments/comment1.xml', 'xl/drawings/commentsDrawing1.vml'}:
                    self.assertEqual(old.read(part), new.read(part), part)
        self.assertFalse(normalize_source_columns(self.output, self.root/'again.xlsx')['changed'])
        self.assertFalse((self.root/'again.xlsx').exists())

    def test_formula_references_names_validation_table_and_chart_follow_fields(self):
        book = load_workbook(self.source)
        sheet = book.active
        sheet['P1'] = '年份'
        sheet['P2'] = '=YEAR(J2)'
        sheet['P3'] = '=SUM($G$2:$H$3)'
        sheet.add_table(Table(displayName='Products', ref='A1:O3'))
        validation = DataValidation(type='whole', operator='greaterThan', formula1='G2')
        validation.add('I2:I3')
        sheet.add_data_validation(validation)
        book.defined_names.add(DefinedName('Sales', attr_text="'产品-数据源'!$G$2:$G$3"))
        book['产品-市场调研']['A5'] = "=SUM('产品-数据源'!G2:G3)"
        book['产品-市场调研']['A6'] = '=G2'
        chart = BarChart()
        chart.add_data(Reference(sheet, min_col=7, min_row=1, max_row=3), titles_from_data=True)
        book['产品-市场调研'].add_chart(chart, 'D5')
        book.save(self.source)
        book.close()
        self.ordered()
        book = load_workbook(self.output)
        try:
            sheet = book.active
            self.assertEqual(sheet['P2'].value, '=YEAR(G2)')
            self.assertEqual(sheet['P3'].value, '=SUM($D$2:$E$3)')
            self.assertEqual(book['产品-市场调研']['A5'].value, "=SUM('产品-数据源'!D2:D3)")
            self.assertEqual(book['产品-市场调研']['A6'].value, '=G2')
            self.assertEqual(book.defined_names['Sales'].attr_text, "'产品-数据源'!$D$2:$D$3")
            self.assertEqual([c.name for c in sheet.tables['Products'].tableColumns][:7],
                             ['#', '图片', 'ASIN', '月销量', '月销售额(¥)', '价格(¥)', '上架时间'])
            validation = sheet.data_validations.dataValidation[0]
            self.assertEqual(str(validation.sqref), 'F2:F3')
            self.assertEqual(validation.formula1, 'D2')
            self.assertEqual(book['产品-市场调研']._charts[0].series[0].val.numRef.f, "'产品-数据源'!$D$2:$D$3")
        finally:
            book.close()
        mapping = {4: 8, 5: 9, 6: 10, 7: 4, 8: 5, 9: 6, 10: 7}
        self.assertEqual(_formula('SUM(G:G)', sheet.title, sheet.title, mapping), 'SUM(D:D)')
        self.assertEqual(_formula('SUM(F2:H3)', sheet.title, sheet.title, mapping), 'SUM((D2:E3,J2:J3))')
        self.assertEqual(_formula('SUM(X)', sheet.title, sheet.title, mapping), 'SUM(X)')

    def test_wps_images_media_and_styles_remain_byte_identical(self):
        original = self.root/'with-images.xlsx'
        images = {'B011111111': self.image, 'B022222222': self.image}
        patch_source_images(self.source, original, images)
        before, payloads = scan_source_images(original)
        normalize_source_columns(original, self.output)
        after, moved = scan_source_images(self.output)
        self.assertEqual([r['cell'] for r in before['products']], [r['cell'] for r in after['products']])
        self.assertEqual(payloads, moved)
        with ZipFile(original) as old, ZipFile(self.output) as new:
            for name in old.namelist():
                if 'media/' in name or 'cellimage' in name.lower() or name == 'xl/styles.xml':
                    self.assertEqual(old.read(name), new.read(name), name)

    def test_floating_image_column_can_move_without_changing_size_or_payload(self):
        book = Workbook()
        sheet = book.active
        sheet.title = '数据源'
        sheet.append(['ASIN', '品牌', '图片', '月销量', '价格(¥)'])
        sheet.append(['B011111111', '品牌', None, 7, 1500])
        sheet.add_image(XLImage(BytesIO(self.image)), 'C2')
        book.save(self.source)
        book.close()
        self.ordered()
        scan, payloads = scan_source_images(self.output)
        self.assertEqual(scan['products'][0]['cell'], 'E2')
        self.assertEqual(payloads['B011111111'], self.image)
        book = load_workbook(self.output)
        try:
            image = book.active._images[0]
            self.assertEqual((image.width, image.height), (80, 60))
        finally:
            book.close()

    def test_market_brand_parent_and_collection_reading_unchanged(self):
        self.ordered()
        values = []
        for path in (self.source, self.output):
            book = load_workbook(path)
            try:
                rows = read_rows(book.active)
                values.append((compute_metrics(rows), select_top_brand_asins(rows)))
            finally:
                book.close()
        self.assertEqual(values[0], values[1])
        self.assertEqual(product_families(self.source), product_families(self.output))
        self.assertEqual(collection_from_workbook(self.source)['asins'], collection_from_workbook(self.output)['asins'])

    def test_workflow_uses_reordered_fingerprint_and_reset_keeps_initial_copy(self):
        before = self.source.read_bytes()
        flow = new_run(self.source, self.root/'batch', site='JP')
        initial = flow.state['current_workbook']
        self.assertNotEqual(initial, flow.state['snapshot'])
        self.assertEqual(flow.state['context'], workbook_context(initial, 'JP', image_preflight=True))
        with patch('shared.source_images.validate_source_images'):
            flow.accept('source_images', {'workbook': initial})
        flow.reset('source_images', '核验调整列后的恢复入口')
        self.assertEqual(flow.state['current_workbook'], initial)
        flow.integrity()
        self.assertEqual(before, self.source.read_bytes())
        self.assertEqual(Path(flow.state['snapshot']).read_bytes(), before)
        Path(initial).write_bytes(b'changed')
        with self.assertRaisesRegex(ValueError, '已变化'):
            flow.integrity()

    def test_shared_formulas_and_calculation_chain_follow_moved_columns(self):
        book = load_workbook(self.source)
        book.active['P1'] = '销售额公式'
        book.active['P2'] = '=G2*I2'
        book.active['P3'] = '=G3*I3'
        book.save(self.source)
        book.close()
        with ZipFile(self.source) as archive:
            parts = {n: archive.read(n) for n in archive.namelist()}
        doc = minidom.parseString(parts['xl/worksheets/sheet1.xml'])
        for cell in xml._all(doc, xml.MAIN, 'c'):
            if cell.getAttribute('r') not in ('P2', 'P3'):
                continue
            formula = xml._children(cell, xml.MAIN, 'f')[0]
            formula.setAttribute('t', 'shared')
            formula.setAttribute('si', '0')
            if cell.getAttribute('r') == 'P2':
                formula.setAttribute('ref', 'P2:P3')
            else:
                for child in list(formula.childNodes):
                    formula.removeChild(child)
        parts['xl/worksheets/sheet1.xml'] = doc.toxml(encoding='utf-8')
        parts['xl/calcChain.xml'] = f'<calcChain xmlns="{xml.MAIN}"><c r="G2" i="1"/><c r="P2"/><c r="A5" i="2"/></calcChain>'.encode()
        with ZipFile(self.source, 'w') as archive:
            for name, payload in parts.items():
                archive.writestr(name, payload)
        self.ordered()
        book = load_workbook(self.output)
        try:
            self.assertEqual(book.active['P2'].value, '=D2*F2')
            self.assertEqual(book.active['P3'].value, '=D3*F3')
        finally:
            book.close()
        with ZipFile(self.output) as archive:
            chain = minidom.parseString(archive.read('xl/calcChain.xml'))
            self.assertEqual([n.getAttribute('r') for n in xml._all(chain, xml.MAIN, 'c')], ['D2', 'P2', 'A5'])

    def test_independent_template_fill_also_reorders_and_preserves_inputs(self):
        import sys
        from modules.product_research.scripts import fill_custom_template as fill
        template = Path(__file__).resolve().parents[2]/'assets'/'产品调研模板.xlsx'
        # 使用旧列序的模板副本，核验独立入口不依赖母版已经调整。
        book = load_workbook(self.source)
        book.save(self.root/'template.xlsx')
        book.close()
        before = self.source.read_bytes()
        argv = ['fill_custom_template.py', '--template', str(self.root/'template.xlsx'),
                '--source', str(self.source), '--output', str(self.output)]
        with patch.object(sys, 'argv', argv), patch.object(fill, 'fill_category_section'):
            self.assertEqual(fill.main(), 0)
        book = load_workbook(self.output)
        try:
            self.assertEqual([c.value for c in book.active[1]][2:7],
                             ['ASIN', '月销量', '月销售额(¥)', '价格(¥)', '上架时间'])
            self.assertEqual(book.active['D3'].value, 9)
            self.assertEqual(book.active['J2'].hyperlink.target, 'https://www.amazon.co.jp/dp/B011111111')
        finally:
            book.close()
        self.assertEqual(self.source.read_bytes(), before)
        book = load_workbook(template, read_only=True)
        try:
            self.assertEqual([c.value for c in book.worksheets[2][1]][2:7],
                             ['ASIN', '月销量', '月销售额($)', '价格($)', '上架时间'])
        finally:
            book.close()


if __name__ == '__main__':
    unittest.main()
