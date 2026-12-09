"""验证新增品牌行的动态定位、源优先、旧模板兼容和网页后备。"""
from pathlib import Path
import tempfile
import unittest
from unittest.mock import Mock,AsyncMock

from openpyxl import Workbook,load_workbook
from competitor_analysis.brand import fill_brand_row,brand_from_byline,collect_brand
from competitor_analysis.prefetch_basics import source_candidates,refresh_basic_cells


class BrandTests(unittest.IsolatedAsyncioTestCase):
    def test_optional_brand_row_keeps_style_and_source_brand(self):
        book=Workbook()
        sheet=book.active
        sheet['A3']='品牌'
        sheet['C4']='其它内容'
        sheet.row_dimensions[3].height=52
        fill_brand_row(sheet,3,{'品牌':'Source Brand'},{'value':'网页品牌'})
        self.assertEqual('Source Brand',sheet['C3'].value)
        self.assertEqual(52,sheet.row_dimensions[3].height)
        self.assertEqual('其它内容',sheet['C4'].value)
        old=book.create_sheet('旧版')
        old['A3']='详情页链接'
        fill_brand_row(old,3,{'品牌':'Brand'})
        self.assertIsNone(old['C3'].value)

    def test_prefetch_source_and_writer_follow_brand_and_shifted_labels(self):
        with tempfile.TemporaryDirectory() as directory:
            before,after=Path(directory)/'before.xlsx',Path(directory)/'after.xlsx'
            book=Workbook()
            sheet=book.active
            sheet.title='示例-竞品分析'
            sheet['A1']='B012345678'
            for row,label in ((3,'品牌'),(4,'详情页链接'),(5,'月销量'),(6,'价格($)'),(7,'上架时间')):
                sheet.cell(row,1,label)
                sheet.cell(row,3,'')
            sheet['C4']='https://www.amazon.com/dp/B012345678'
            source=book.create_sheet('示例-数据源')
            source.append(['ASIN','品牌','月销量','价格($)','上架时间','产品卖点'])
            source.append(['B012345678','AbC Brand',0,19.5,'2026-12-01','原始卖点'])
            book.save(before)
            book.close()
            candidates=source_candidates(before,['B012345678'])
            self.assertEqual('AbC Brand',candidates['B012345678']['brand'][0]['value'])
            product={'asin':'B012345678','brand':candidates['B012345678']['brand'][0],
                'fields':{k:{'value':v} for k,v in {'monthly_sales':0,'price':19.5,'listed_at':'2026-12-01'}.items()}}
            refresh_basic_cells(before,after,{'B012345678':product})
            book=load_workbook(after)
            self.assertEqual(['AbC Brand',0,19.5,'2026-12-01'],[book.active[c].value for c in ('C3','C5','C6','C7')])
            self.assertEqual('https://www.amazon.com/dp/B012345678',book.active['C4'].value)
            book.close()

    async def test_same_page_brand_prefers_source_then_explicit_byline(self):
        page=Mock(url='https://www.amazon.com/dp/B012345678')
        result=await collect_brand(page,'B012345678',[{'value':'Source','source':'workbook'}])
        self.assertEqual('Source',result['value'])
        page.locator.assert_not_called()
        page.locator.return_value=Mock(count=AsyncMock(return_value=1),all_inner_texts=AsyncMock(return_value=['Visit the Example Brand Store']))
        result=await collect_brand(page,'B012345678',[])
        self.assertEqual('Example Brand',result['value'])
        self.assertIsNone(brand_from_byline('Sold by Example Seller'))
        self.assertEqual('Generic',brand_from_byline('Brand: Generic'))
        page.url='https://www.amazon.com/dp/B087654321'
        with self.assertRaisesRegex(ValueError,'ASIN'): await collect_brand(page,'B012345678',[])


if __name__=='__main__': unittest.main()
