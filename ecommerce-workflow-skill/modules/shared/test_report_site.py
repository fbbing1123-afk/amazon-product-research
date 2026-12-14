"""验证国家优先级、标题富文本保护以及含图片部件的定点修改。"""
from copy import deepcopy
from pathlib import Path
import tempfile
import unittest
from zipfile import ZipFile

from openpyxl import Workbook,load_workbook
from openpyxl.cell.rich_text import CellRichText,TextBlock
from openpyxl.cell.text import InlineFont

from shared.product_identity import title_for_site
from shared.report_site import normalize_competitor_title,resolve_report_site
from shared.research_workflow import new_run
from shared.quality_gates import validate_competitor_title_format,QualityGateError


class ReportSiteTests(unittest.TestCase):
    def setUp(self):
        self.temp=tempfile.TemporaryDirectory();self.addCleanup(self.temp.cleanup)
        self.root=Path(self.temp.name)
        self.source=self.root/'input.xlsx'
        book=Workbook();sheet=book.active;sheet.title='竞品分析'
        sheet['A1']=CellRichText(['4. 竞品分析 - ',TextBlock(InlineFont(b=True,color='FFFF0000'),'u'),TextBlock(InlineFont(i=True),'s'),' : B012345678'])
        sheet.merge_cells('A1:D1');sheet.row_dimensions[1].height=28
        sheet['A4']='详情页链接';sheet['C4']='https://www.amazon.com/dp/B012345678'
        sheet=book.create_sheet('商品-数据源');sheet.append(['ASIN','商品详情页链接'])
        sheet.append(['B012345678','https://www.amazon.co.uk/dp/B012345678'])
        book.create_sheet('市场调研')['A3']='B012345678'
        book.save(self.source);book.close()
        # 不透明图片部件模拟不能经整体重存丢弃的扩展资源。
        with ZipFile(self.source,'a') as archive:archive.writestr('xl/media/opaque-test.bin',b'original-image-part')

    def test_source_beats_old_title_and_competitor_links_but_user_beats_source(self):
        book=load_workbook(self.source,rich_text=True)
        self.assertEqual('UK',resolve_report_site(book))
        self.assertEqual('DE',resolve_report_site(book,'德国'))
        self.assertEqual('UK',resolve_report_site(book,'GB'))
        book.close()

    def test_zip_patch_keeps_every_unrelated_part_and_rich_fonts(self):
        before=self.source.read_bytes();output=self.root/'result.xlsx'
        result=normalize_competitor_title(self.source,output)
        self.assertTrue(result['changed'])
        old=load_workbook(self.source,rich_text=True);new=load_workbook(output,rich_text=True)
        original=old['竞品分析']['A1'].value;title=new['竞品分析']['A1'].value
        self.assertEqual('4. 竞品分析 - UK : B012345678',str(title))
        self.assertEqual(original[1].font,title[1].font)
        self.assertEqual(original[2].font,title[2].font)
        self.assertEqual(old['竞品分析']['A1'].style_id,new['竞品分析']['A1'].style_id)
        self.assertEqual(28,new['竞品分析'].row_dimensions[1].height)
        old.close();new.close()
        with ZipFile(self.source) as a,ZipFile(output) as b:
            changed=[n for n in a.namelist() if a.read(n)!=b.read(n)]
        self.assertEqual(['xl/worksheets/sheet1.xml'],changed)
        self.assertEqual(before,self.source.read_bytes())
        validate_competitor_title_format(output,self.source)
        again=normalize_competitor_title(output,self.root/'again.xlsx')
        self.assertFalse(again['changed']);self.assertFalse((self.root/'again.xlsx').exists())

    def test_explicit_site_is_used_for_creation_and_title_gate(self):
        flow=new_run(self.source,self.root/'run',site='DE')
        self.assertEqual('DE',flow.state['context']['site'])
        current=Path(flow.state['current_workbook'])
        book=load_workbook(current,rich_text=True)
        self.assertIn('DE',str(book['竞品分析']['A1'].value));book.close()
        self.assertEqual(self.source.read_bytes(),Path(flow.state['snapshot']).read_bytes())
        validate_competitor_title_format(current,self.source,site='DE')
        with self.assertRaises(QualityGateError):validate_competitor_title_format(current,self.source,site='UK')
        with ZipFile(current,'a') as archive:archive.writestr('tamper.txt','changed')
        with self.assertRaisesRegex(ValueError,'已变化'):flow.integrity()

    def test_missing_marker_and_other_country_codes_keep_asin_and_font_runs(self):
        text=CellRichText([TextBlock(InlineFont(b=True),'竞品分析'),'：B012345678'])
        original=deepcopy(text)
        for site in ('JP','AU','IT','ES','CA','FR','US'):
            result=title_for_site(text,site)
            self.assertEqual(f'竞品分析-{site}：B012345678',str(result))
            self.assertEqual(original[0].font,result[0].font)
            self.assertEqual(str(original),str(text))
        self.assertEqual('竞品分析–CA : B012345678',title_for_site('竞品分析–uk : B012345678','加拿大'))


if __name__=='__main__':unittest.main()
