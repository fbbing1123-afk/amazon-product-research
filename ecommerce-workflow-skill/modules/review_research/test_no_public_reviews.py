"""明确零评论与空导出严格分开，源页不伪造评论记录。"""
import hashlib
import json
from pathlib import Path
import tempfile
import unittest

from openpyxl import Workbook, load_workbook
from PIL import Image
from review_research.download_sellersprite_reviews import read_export, export_status
from review_research.no_public_reviews import SOURCE
from review_research.missing_review_entry import save_notice
from competitor_analysis.sellersprite_review_analysis import make_packet, combine
from competitor_analysis.merge_review_sources import merge_sources, verify_analysis
from competitor_analysis.review_mentions import report_points
from shared.research_workflow import download_sources
from shared.review_completion import validate_sources


class NoPublicReviewsTests(unittest.TestCase):
    def setUp(self):
        self.directory=tempfile.TemporaryDirectory()
        self.addCleanup(self.directory.cleanup)
        self.root=Path(self.directory.name)
        self.asin='B012345678'
        self.image=self.root/'native-zero.png'
        with Image.new('RGB',(300,100),'white') as image:
            image.save(self.image)
        self.path=self.root/'evidence.json'
        self.data={'source':SOURCE,'asin':self.asin,'native_asin':self.asin,
            'page_url':f'https://www.amazon.com/dp/{self.asin}?th=1','product_title':'测试商品',
            'observed_at':'2026-12-04T03:00:00+00:00','declared_count':0,
            'reviews_text':'There are 0 customer reviews.','screenshot_file':str(self.image),
            'screenshot_sha256':hashlib.sha256(self.image.read_bytes()).hexdigest()}
        self.save()

    def save(self):
        self.path.write_text(json.dumps(self.data),encoding='utf-8')

    def analysis(self):
        packet=make_packet(self.path,self.asin)
        packet_path=self.root/'packet.json'
        packet_path.write_text(json.dumps(packet),encoding='utf-8')
        results=[]
        for kind in ('advantages','disadvantages'):
            result={key:packet[key] for key in ('schema','asin','packet_digest')}
            result.update(kind=kind,reviewed_numbers=[],points=[],no_supported_points_reason='当前页面无公开评论')
            target=self.root/(kind+'.json')
            target.write_text(json.dumps(result),encoding='utf-8')
            results.append(target)
        return combine(packet_path,*results)

    def test_zero_evidence_keeps_distinct_status_and_no_fake_rows(self):
        source=read_export(self.path,self.asin)
        self.assertEqual('no_public_reviews',export_status(source,'imported'))
        self.assertEqual([],source['reviews'])
        records=download_sources({'sources':[{'asin':self.asin,'status':'no_public_reviews',
                                             'source_file':str(self.path)}]},self.root,[self.asin])
        self.assertEqual({str(self.image):self.data['screenshot_sha256']},records[0]['supporting_files'])
        analysis=self.analysis()
        for kind in ('advantages','disadvantages'):
            self.assertEqual(['暂无公开评论'],report_points(analysis,kind))
        book=Workbook();sheet=book.active;sheet.title='测试-竞品分析'
        sheet['A1']=self.asin
        sheet['A2']='详情页链接';sheet['C2']=f'https://www.amazon.com/dp/{self.asin}'
        sheet['A3']='优点';sheet['C3']='暂无公开评论'
        sheet['A4']='缺点';sheet['C4']='暂无公开评论'
        original=self.root/'original.xlsx';book.save(original);book.close()
        output=self.root/'merged.xlsx';merge_sources(original,output,[analysis])
        report=validate_sources(output,[analysis])
        self.assertEqual({'products':1,'reviews':0,'sources':1},report)
        book=load_workbook(output)
        self.assertEqual(1,book['评价数据源'].max_row)
        book.close()

    def test_incomplete_wrong_target_and_positive_review_text_are_rejected(self):
        original=dict(self.data)
        for changes in ({'native_asin':'B087654321'},{'declared_count':False},{'declared_count':1},
                        {'page_url':f'https://www.amazon.com/dp/B087654321'},
                        {'reviews_text':'评论下载失败'},{'reviews_text':'There are 1 customer reviews.'},
                        {'screenshot_file':'native-zero.png'},{'observed_at':'2026-12-04T03:00:00'}):
            with self.subTest(changes=changes):
                self.data={**original,**changes};self.save()
                with self.assertRaises(ValueError):read_export(self.path,self.asin)

    def test_screenshot_change_invalidates_existing_packet(self):
        self.analysis()
        with Image.new('RGB',(300,100),'blue') as image:image.save(self.image)
        with self.assertRaisesRegex(ValueError,'截图'):
            make_packet(self.path,self.asin)

    def test_empty_plugin_excel_cannot_be_labeled_as_confirmed_zero(self):
        book=Workbook();book.active.title=f'{self.asin}-Reviews(0)'
        book.active.append(['ASIN','标题','内容','VP评论','Vine Voice评论','星级','评论链接','评论时间','赞同数'])
        source=self.root/'empty.xlsx';book.save(source);book.close()
        with self.assertRaisesRegex(ValueError,'零评论页面证据'):
            download_sources({'sources':[{'asin':self.asin,'status':'no_public_reviews',
                                         'source_file':str(source)}]},self.root,[self.asin])

    def test_missing_download_entry_uses_user_label_without_native_zero_proof(self):
        record=save_notice(self.asin,f'https://www.amazon.com/dp/{self.asin}',self.root/'no-entry')
        self.path=Path(record['source_file'])
        source=read_export(self.path,self.asin)
        self.assertEqual('no_download_entry',export_status(source,'imported'))
        self.assertEqual({},source['supporting_files'])
        self.assertNotIn('declared_count',json.loads(self.path.read_text(encoding='utf-8')))
        self.assertEqual(1,len(download_sources({'sources':[record]},self.root,[self.asin])))
        analysis=self.analysis()
        self.assertEqual(['无评论'],report_points(analysis,'advantages'))
        self.assertEqual(['无评论'],report_points(analysis,'disadvantages'))
        book=Workbook();sheet=book.active;sheet.title='测试-竞品分析'
        sheet['A1']=self.asin;sheet['A2']='详情页链接'
        sheet['C2']=f'https://www.amazon.com/dp/{self.asin}'
        sheet['A3']='优点';sheet['C3']='无评论';sheet['A4']='缺点';sheet['C4']='无评论'
        original=self.root/'original.xlsx';book.save(original);book.close()
        output=self.root/'merged.xlsx';merge_sources(original,output,[analysis])
        self.assertEqual({'products':1,'reviews':0,'sources':1},validate_sources(output,[analysis]))
        data=json.loads(self.path.read_text(encoding='utf-8'))
        for changes in ({'plugin_ready':False},{'plugin_asin':'B087654321'},{'entry_count':1},
                        {'entry_count':False}):
            with self.subTest(changes=changes):
                self.path.write_text(json.dumps({**data,**changes}),encoding='utf-8')
                with self.assertRaises(ValueError):read_export(self.path,self.asin)


if __name__=='__main__':unittest.main()
