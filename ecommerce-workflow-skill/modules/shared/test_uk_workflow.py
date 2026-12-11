"""英国站身份、货币、无入口凭证及关键词间隔行回归，不访问网站。"""
import json
from pathlib import Path
from types import SimpleNamespace
import tempfile
import unittest
from unittest.mock import patch

from openpyxl import Workbook

from shared.product_identity import product_asin, product_url, site_from_product_url
from shared.sellersprite_plugin_login import LOGIN_PROMPT
from competitor_analysis.collect_basic_facts import parse_plugin_panel
from competitor_analysis.prefetch_basics import source_candidates
from product_research.scripts.populate_market_summary import prepare_inputs
from review_research.missing_review_entry import save_notice, read_notice
from shared.quality_gates import validate_keyword_research, QualityGateError
from shared.product_identity import title_for_site
from competitor_analysis.populate_basics import fill_basic_fact_rows


class UKWorkflowTests(unittest.TestCase):
    def setUp(self):
        self.temp=tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root=Path(self.temp.name)

    def test_product_identity_keeps_marketplace_and_rejects_other_hosts(self):
        self.assertEqual('B012345678', product_asin('https://www.amazon.co.uk/dp/B012345678?psc=1'))
        self.assertEqual('UK',site_from_product_url(product_url('B012345678','UK')))
        for url in ('https://amazon.co.uk.evil.test/dp/B012345678','https://user@www.amazon.co.uk/dp/B012345678'):
            with self.assertRaises(ValueError): product_asin(url)

    def test_uk_plugin_price_is_pounds_and_default_us_still_rejects_uk(self):
        text='ASIN:B012345678\n近30天销量(父体):0\n价格:£79.99\n上架时间:2026-01-02'
        result=parse_plugin_panel(text,'B012345678',product_url('B012345678','UK'),site='UK')
        self.assertEqual(79.99,result['fields']['price']['value'])
        self.assertEqual(0,result['fields']['monthly_sales']['value'])
        with self.assertRaises(ValueError): parse_plugin_panel(text,'B012345678',product_url('B012345678','UK'))

    def test_uk_links_override_old_template_currency_without_editing_source(self):
        book=Workbook()
        sheet=book.active
        sheet.title='商品-数据源'
        sheet.append(['ASIN','商品详情页链接','价格($)','月销售额($)','月销量','品牌','产品卖点','上架时间','评分数'])
        sheet.append(['B012345678',product_url('B012345678','UK'),79.99,159.98,2,'测试品牌','真实卖点','2026-01-02',3])
        path=self.root/'input.xlsx'
        book.save(path)
        before=path.read_bytes()
        metrics=prepare_inputs(book,self.root/'metrics')
        book.close()
        self.assertEqual('£',metrics['currency_symbol'])
        self.assertEqual(79.99,metrics['avg_price'])
        self.assertEqual(1,metrics['source_asin_count'])
        candidates=source_candidates(path,['B012345678'],site='UK')
        self.assertEqual(79.99,candidates['B012345678']['price'][0]['value'])
        self.assertEqual(before,path.read_bytes())

    def test_no_entry_notice_accepts_actual_uk_origin_with_all_other_checks(self):
        result=save_notice('B012345678',product_url('B012345678','UK'),self.root/'notice')
        self.assertEqual('UK',read_notice(Path(result['source_file']),'B012345678')['site'])
        with self.assertRaises(ValueError): read_notice(Path(result['source_file']),'B098765432')

    def test_amazon_buyer_login_is_not_sellersprite_plugin_login(self):
        self.assertIsNone(LOGIN_PROMPT.search('主人~需要登录亚马逊买家账号哦！'))
        self.assertIsNone(LOGIN_PROMPT.search('需要登录 Amazon 买家账号'))
        self.assertIsNotNone(LOGIN_PROMPT.search('请先登录卖家精灵'))

    def keyword_book(self):
        book=Workbook()
        sheet=book.active
        sheet.title='市场调研'
        sheet['A4']='关键词'
        for row in (5,6):
            sheet.cell(row,1,f'keyword{row}').hyperlink=f'https://www.amazon.co.uk/s?k=keyword{row}'
            for column in range(5,10): sheet.cell(row,column,10)
        sheet['A8']='2. 所属平台分类及常用分类节点'
        path=self.root/'keywords.xlsx'
        book.save(path)
        book.close()
        return path

    def test_trailing_empty_separator_is_not_a_missing_keyword(self):
        path=self.keyword_book()
        images={(r,2):SimpleNamespace(real=True,payload_size=(1200,400),display_size=(400,120)) for r in (5,6)}
        with patch('shared.quality_gates.sheet_image_evidence',return_value=images):
            report=validate_keyword_research(path)
        self.assertEqual(2,report.metrics['rows'])

    def test_title_country_split_across_rich_runs_keeps_fonts_and_asins(self):
        from openpyxl.cell.rich_text import CellRichText,TextBlock
        from openpyxl.cell.text import InlineFont
        value=CellRichText(['4. 竞品分析-',TextBlock(InlineFont(rFont='微软雅黑',sz=11,b=True),'US'),'：B012345678'])
        result=title_for_site(value,'UK')
        self.assertEqual('4. 竞品分析-UK：B012345678',str(result))
        self.assertEqual(value[1].font,result[1].font)
        self.assertEqual('US',value[1].text)

    def test_observed_unavailable_fields_are_labels_not_zero(self):
        sheet=Workbook().active
        sheet['A1'],sheet['A2'],sheet['A3']='销量','价格','上架时间'
        record={'ASIN':'B012345678','商品详情页链接':product_url('B012345678','UK'),'价格($)':79.99}
        unavailable={'value':None,'availability':'unavailable','source':'sellersprite_plugin',
                     'page_url':record['商品详情页链接'],'observed_at':'2026-12-11T07:00:00+00:00','reason':'插件N/A或未提供'}
        fill_basic_fact_rows(sheet,3,record,{'monthly_sales':unavailable,'listed_at':unavailable})
        self.assertEqual('暂无数据',sheet['C1'].value)
        self.assertEqual('页面未提供',sheet['C3'].value)
        self.assertEqual('价格(£)',sheet['A2'].value)
        self.assertEqual(79.99,sheet['C2'].value)

    def test_review_cells_accept_uk_links_and_keep_exact_asin_column(self):
        from competitor_analysis.sellersprite_review_analysis import locate_cells
        book=Workbook()
        sheet=book.active
        sheet.title='产品-竞品分析'
        sheet['A1']='竞品分析-UK：B012345678'
        sheet['A4']='详情页链接'
        sheet['C4']=product_url('B012345678','UK')
        sheet['B5'],sheet['B6']='优点','缺点'
        path=self.root/'review-cells.xlsx'
        book.save(path)
        book.close()
        self.assertEqual(('产品-竞品分析',{'advantages':'C5','disadvantages':'C6'}),locate_cells(path,'B012345678'))


if __name__=='__main__':
    unittest.main()
