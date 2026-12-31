"""验证清洗决定完整性、独立选款入口以及筛选副本的图片和格式保护。"""
from contextlib import redirect_stdout, redirect_stderr
from copy import deepcopy
from io import BytesIO, StringIO
from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import patch
from zipfile import ZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.comments import Comment
from openpyxl.drawing.image import Image as ExcelImage
from openpyxl.styles import Border, Font, Side
from PIL import Image

from product_screening import validate_screening, write_screened_copy
from research_inputs import read_table
from select_keyword_asins import main as select_main, ITEMS
from shared.cell_image_embedding import embed_final_images
from shared.research_workflow import sha, write_json
from shared.source_images import scan_source_images
from competitor_analysis.populate_basics import brand_rank_labels


class ScreeningTests(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.root = Path(temporary.name)
        self.source = self.root / 'original.xlsx'
        self.asins = ['B011111111', 'B022222222', 'B033333333']
        book = Workbook()
        sheet = book.active
        sheet.title = 'Competitor Analysis'
        sheet.append(['图片', 'ASIN', '品牌', '月销量', '价格', '评分', '核心产品名'])
        for i, asin in enumerate(self.asins, 2):
            sheet.append([None, asin, 'Generic', 1000 - i, 20, 4.5, '可比产品'])
            sheet.cell(i, 2).hyperlink = f'https://www.amazon.com/dp/{asin}'
            sheet.cell(i, 2).comment = Comment('保留商品备注', '测试')
            sheet.cell(i, 2).border = Border(bottom=Side(style='thin', color='FF112233'))
            sheet.cell(i, 2).font = Font(name='宋体', color='FF0000FF')
            sheet.cell(i, 7).value = CellRichText('商品', TextBlock(InlineFont(b=True), '原文'))
            sheet.row_dimensions[i].height = 80
            buffer = BytesIO()
            Image.new('RGB', (70, 60), ('red', 'green', 'blue')[i - 2]).save(buffer, format='PNG')
            buffer.seek(0)
            sheet.add_image(ExcelImage(buffer), f'A{i}')
        sheet.column_dimensions['B'].width = 20
        sheet.auto_filter.ref = 'A1:G4'
        other = book.create_sheet('说明')
        other['A1'] = '原始说明保留'
        book.save(self.source)
        book.close()
        self.document = dict(main=self.asins[0], site='US', source_sha256=sha(self.source), decisions={
            self.asins[0]: dict(status='保留', reason='主商品'),
            self.asins[1]: dict(status='排除', reason='核心用途不相关'),
            self.asins[2]: dict(status='不确定保留', reason='规格资料不足', missing=['五点']),
        })

    def validate(self, document=None):
        return validate_screening(self.document if document is None else document, self.asins,
                                  main=self.asins[0], site='US', source_hash=sha(self.source))

    def test_requires_complete_batch_and_reasons_without_excluding_main(self):
        cases = []
        for key, value in [('main', self.asins[1]), ('site', 'JP'), ('site', None), ('source_sha256', 'wrong')]:
            document = deepcopy(self.document)
            document[key] = value
            cases.append(document)
        for change in ('missing', 'extra', 'reason', 'status', 'exclude_main'):
            document = deepcopy(self.document)
            if change == 'missing':
                document['decisions'].pop(self.asins[-1])
            elif change == 'extra':
                document['decisions']['B044444444'] = dict(status='保留', reason='其它批商品')
            elif change == 'exclude_main':
                document['decisions'][self.asins[0]]['status'] = '排除'
            else:
                document['decisions'][self.asins[-1]][change] = ''
            cases.append(document)
        for document in cases:
            with self.subTest(document=document), self.assertRaises(ValueError):
                self.validate(document)
        result = self.validate()
        self.assertEqual(result['retained_asins'], [self.asins[0], self.asins[2]])
        self.assertEqual(result['uncertain_asins'], [self.asins[2]])

    def check_copy(self, source):
        original = source.read_bytes()
        output = self.root / (source.stem + '-AI自动筛选数据源.xlsx')
        write_screened_copy(source, output, self.validate())
        data, _, _ = read_table(output)
        self.assertEqual(list(data), [self.asins[0], self.asins[2]])
        self.assertEqual(data[self.asins[2]]['AI资料缺项'], '五点')
        before, after = load_workbook(source, rich_text=True), load_workbook(output, rich_text=True)
        try:
            old, new = before.active, after.active
            columns = {c.value: c.column for c in new[1]}
            for row in (2, 4):
                for label in ('ASIN', '月销量', '评分', '核心产品名'):
                    old_column = next(c.column for c in old[1] if c.value == label)
                    left, right = old.cell(row, old_column), new.cell(row, columns[label])
                    self.assertEqual(left.value, right.value)
                    self.assertEqual(left._style, right._style)
                    self.assertEqual(left.hyperlink and left.hyperlink.target, right.hyperlink and right.hyperlink.target)
                self.assertEqual(new.cell(row, columns['ASIN']).comment.text, '保留商品备注')
                self.assertEqual(new.row_dimensions[row].height, old.row_dimensions[row].height)
            self.assertIsNone(new.cell(3, columns['ASIN']).value)
            self.assertIsNone(new.cell(3, columns['ASIN']).comment)
            self.assertEqual(new.column_dimensions['B'].width, 20)
        finally:
            before.close()
            after.close()
        with ZipFile(source) as left, ZipFile(output) as right:
            for name in left.namelist():
                if name.startswith('xl/media/') or name in ('xl/styles.xml', 'xl/worksheets/sheet2.xml', 'xl/cellimages.xml'):
                    self.assertEqual(left.read(name), right.read(name), name)
        scan, _ = scan_source_images(output)
        self.assertEqual([(r['asin'], r['status']) for r in scan['products']],
                         [(self.asins[0], 'present'), (self.asins[2], 'present')])
        self.assertEqual(source.read_bytes(), original)

    def test_source_copy_preserves_styles_links_rich_text_and_surviving_floating_pictures(self):
        self.check_copy(self.source)

    def test_source_copy_preserves_wps_cell_images(self):
        embedded = self.root / 'embedded.xlsx'
        embed_final_images(self.source, embedded)
        self.check_copy(embedded)

    def test_standalone_selection_requires_cleaning_and_rejects_excluded_scores(self):
        screening = self.root / 'screening.json'
        scores = self.root / 'scores.json'
        write_json(screening, self.document)
        review = dict(main=self.asins[0], weights=dict.fromkeys(ITEMS, 1),
                      matches={self.asins[2]: dict.fromkeys(ITEMS, 100)})
        write_json(scores, review)
        argv = ['select_keyword_asins.py', '--ai-export', str(self.source), '--asin', self.asins[0],
                '--scores', str(scores)]
        with patch.object(sys, 'argv', argv), redirect_stderr(StringIO()), self.assertRaises(SystemExit):
            select_main()
        stream = StringIO()
        with patch.object(sys, 'argv', argv + ['--screening', str(screening)]), redirect_stdout(stream):
            select_main()
        import json
        result = json.loads(stream.getvalue())
        self.assertNotIn(self.asins[1], result['competitor_asins'])
        review['matches'][self.asins[1]] = dict.fromkeys(ITEMS, 100)
        write_json(scores, review)
        with patch.object(sys, 'argv', argv + ['--screening', str(screening)]), \
                redirect_stderr(StringIO()), self.assertRaises(SystemExit):
            select_main()

    def test_brand_label_matches_actual_representative_using_complete_market_ranking(self):
        book = load_workbook(self.source)
        try:
            labels = brand_rank_labels(book.active, [self.asins[2]])
            self.assertEqual(labels[self.asins[2]], 'Generic（数量占比第一/月销量占比第一）')
            book.active['F2'] = None
            labels = brand_rank_labels(book.active, [self.asins[0], self.asins[2]])
            self.assertIn(self.asins[2], labels)
            self.assertNotIn(self.asins[0], labels)
        finally:
            book.close()


if __name__ == '__main__':
    unittest.main()
