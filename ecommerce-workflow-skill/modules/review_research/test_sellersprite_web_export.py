"""网页导出恢复的来源、选样及原字段保护回归。"""
import hashlib
import json
from pathlib import Path
import tempfile
import unittest

from openpyxl import Workbook
from review_research.download_sellersprite_reviews import read_export
from competitor_analysis.sellersprite_review_analysis import make_packet


class WebExportTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.path = Path(self.temp.name) / '平台原始导出.xlsx'
        self.asin = 'B012345678'
        book = Workbook(); sheet = book.active; sheet.title = '评论信息'
        sheet.append(['评论ID','ASIN','星级','评论时间','标题','标题 (翻译)','内容','内容(翻译)','点赞','VP评论','Vine评论','正向反馈点'])
        sheet.append(['USR123456789','B087654321',1,'2026年12月1日','Broken','破损','Arrived cracked','到货破损',3,'是','否','不得参与分析的标签'])
        sheet.append(['USR987654321',self.asin,5,'2026年12月2日','Great','好','Easy to use','使用方便',1,'否','是','旧标签'])
        book.create_sheet('Note'); book.save(self.path); book.close()
        self.proof = {'asin':self.asin,'source':'sellersprite_web_original_review_export',
            'page_url':f'https://www.sellersprite.com/v3/ai-review-analysis/details?list=123&asin={self.asin}',
            'source_file':str(self.path),'declared_count':2}
        self.save_proof()

    def save_proof(self):
        self.proof['source_sha256'] = hashlib.sha256(self.path.read_bytes()).hexdigest()
        (self.path.parent/'download.json').write_text(json.dumps(self.proof),encoding='utf-8')

    def test_original_fields_and_selection(self):
        data = read_export(self.path,self.asin)
        self.assertEqual(data['source'],'sellersprite_web_original_review_export')
        self.assertEqual(data['reviews'][0]['raw']['VP评论'],'是')
        self.assertEqual(data['reviews'][0]['source_row_asin'],'B087654321')
        self.assertEqual(data['reviews'][0]['helpful_count'],3)
        packet = make_packet(self.path,self.asin)
        self.assertEqual(packet['trusted_count'],2)
        self.assertEqual(packet['samples']['disadvantages'][0]['body'],'Arrived cracked')
        self.assertNotIn('正向反馈点', packet['samples']['disadvantages'][0].keys())

    def test_rejects_wrong_target_and_changed_file(self):
        with self.assertRaises(ValueError):read_export(self.path,'B099999999')
        self.proof['source_sha256']='0'*64
        (self.path.parent/'download.json').write_text(json.dumps(self.proof),encoding='utf-8')
        with self.assertRaises(ValueError):read_export(self.path,self.asin)

    def test_rejects_wrong_count(self):
        self.proof['declared_count']=0;self.save_proof()
        with self.assertRaises(ValueError):read_export(self.path,self.asin)

    def test_proof_requires_https_exact_report_and_absolute_path(self):
        original=dict(self.proof)
        for changes in (
            {'page_url':original['page_url'].replace('https:','http:')},
            {'page_url':original['page_url']+'&list=456'},
            {'page_url':original['page_url'].replace('www.sellersprite.com','www.sellersprite.com:444')},
            {'source_file':self.path.name}, {'declared_count':True}, {'declared_count':2.0},
        ):
            with self.subTest(changes=changes):
                self.proof={**original,**changes};self.save_proof()
                with self.assertRaises(ValueError):read_export(self.path,self.asin)

    def test_packet_and_workflow_bind_download_evidence(self):
        from shared.research_workflow import download_sources
        packet=make_packet(self.path,self.asin)
        sources=download_sources({'sources':[{'asin':self.asin,'source_file':str(self.path)}]},self.path.parent,[self.asin])
        self.assertEqual(packet['source_evidence']['download_evidence_sha256'],sources[0]['download_evidence_sha256'])
        self.proof['page_url']=self.proof['page_url'].replace('list=123','list=456')
        self.save_proof()
        self.assertNotEqual(packet['packet_digest'],make_packet(self.path,self.asin)['packet_digest'])

    def test_web_source_flows_through_annotations_and_merged_source(self):
        from competitor_analysis.sellersprite_review_analysis import combine,agent_prompt
        from competitor_analysis.annotate_review_export import annotate_export
        from competitor_analysis.merge_review_sources import merge_sources
        from competitor_analysis.review_mentions import MENTION_SCOPE
        from openpyxl import load_workbook
        packet=make_packet(self.path,self.asin)
        packet_path=self.path.parent/'packet.json'
        packet_path.write_text(json.dumps(packet),encoding='utf-8')
        results=[]
        for kind,text in (('advantages','使用方便'),('disadvantages','到货破损')):
            result={'schema':packet['schema'],'asin':self.asin,'packet_digest':packet['packet_digest'],
                    'kind':kind,'reviewed_numbers':[1],'points':[{'text':text,'review_numbers':[1]}],
                    'evidence_scope':MENTION_SCOPE}
            path=self.path.parent/(kind+'.json');path.write_text(json.dumps(result),encoding='utf-8');results.append(path)
        analysis=combine(packet_path,*results)
        source=read_export(self.path,self.asin)
        annotated=self.path.parent/'annotated-source.xlsx'
        before=self.path.read_bytes()
        annotate_export(packet,analysis,annotated)
        checked=read_export(annotated,self.asin,validated_source=source)
        self.assertEqual('到货破损',checked['reviews'][0]['raw']['差评原因'])
        self.assertEqual('使用方便',checked['reviews'][1]['raw']['优点归纳'])
        self.assertEqual(before,self.path.read_bytes())
        self.assertNotIn('不得参与分析的标签',agent_prompt(packet,'disadvantages'))
        book=Workbook();book.active.title='竞品分析';book.active['A1']=self.asin
        workbook=self.path.parent/'report.xlsx';book.save(workbook);book.close()
        output=self.path.parent/'merged.xlsx';merge_sources(workbook,output,[analysis])
        book=load_workbook(output)
        self.addCleanup(book.close)
        self.assertEqual(3,book['评价数据源'].max_row)
        self.assertEqual('USR123456789',book['评价数据源']['B2'].value)
        self.assertEqual('https://www.amazon.com/gp/customer-reviews/R123456789',book['评价数据源']['B2'].hyperlink.target)

    def test_review_id_link_keeps_original_display_value(self):
        from competitor_analysis.merge_review_sources import sheet_xml
        xml,links = sheet_xml(['评论ID'],[['USR123456789']],[0,1,2])
        self.assertIn(b'USR123456789',xml)
        from xml.etree import ElementTree as ET
        self.assertEqual([r.get('Target') for r in ET.fromstring(links)],
                         ['https://www.amazon.com/gp/customer-reviews/R123456789'])

    def test_annotated_copy_must_preserve_all_original_values(self):
        from openpyxl import load_workbook
        source=read_export(self.path,self.asin)
        book=load_workbook(self.path);sheet=book['评论信息']
        for col,name in enumerate(['优点归纳','差评原因','分析说明'],13):sheet.cell(1,col,name)
        target=self.path.parent/'annotated.xlsx';book.save(target)
        self.assertEqual(read_export(target,self.asin,validated_source=source)['review_count'],2)
        sheet.cell(2,7,'Changed original');book.save(target)
        with self.assertRaises(ValueError):read_export(target,self.asin,validated_source=source)


if __name__=='__main__':unittest.main()
