"""父体用户评论的真实导入、跨商品隔离及WPS成品局部重跑回归。"""
import json
from pathlib import Path
import tempfile
import unittest
from zipfile import ZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Border, Side

from review_research.user_review_source import import_user_source, save_missing_source
from review_research.download_sellersprite_reviews import read_export
from competitor_analysis.sellersprite_review_analysis import make_packet, combine
from competitor_analysis.annotate_review_export import annotate_export
from competitor_analysis.rerun_review_batch import rerun_batch
from shared.review_completion import validate_sources


class UserReviewSourceTests(unittest.TestCase):
    def setUp(self):
        self.temporary=tempfile.TemporaryDirectory()
        self.addCleanup(self.temporary.cleanup)
        self.root=Path(self.temporary.name)
        self.asin='B012345678'
        self.parent='B011111111'
        self.missing='B022222222'
        self.report=self.root/'原报告.xlsx'
        book=Workbook()
        sheet=book.active
        sheet.title='测试-竞品分析'
        sheet['A1']=self.asin+'/'+self.missing
        sheet['A2']='详情页链接'
        sheet['A3']='优点'
        sheet['A4']='缺点'
        sheet['A5']='总结及改进方式'
        for col,asin in enumerate((self.asin,self.missing),3):
            sheet.cell(2,col,f'https://www.amazon.com/dp/{asin}')
            for row in (3,4,5):
                cell=sheet.cell(row,col,'旧内容')
                cell.border=Border(bottom=Side(style='thin'))
        sheet.merge_cells('C5:D5')
        sheet.column_dimensions['C'].width=30
        sheet.row_dimensions[3].height=150
        source=book.create_sheet('商品-数据源')
        source.append(['ASIN','父ASIN'])
        for row in ((self.asin,self.parent),('B087654321',self.parent),(self.missing,self.missing)):
            source.append(row)
        source=book.create_sheet('评价数据源')
        source.append(['旧列'])
        source.append(['旧内容'])
        source['A1'].border=Border(bottom=Side(style='thin'))
        source['A2'].border=Border(bottom=Side(style='thin'))
        book.save(self.report)
        book.close()
        # 原生扩展对象必须按字节保留，不能靠普通Excel库重存。
        with ZipFile(self.report,'a') as archive:
            archive.writestr('xl/media/native-cell-image.bin',b'WPS-native-image')
        self.export=self.root/f'用户原评论({self.parent}).xlsx'
        book=Workbook()
        sheet=book.active
        sheet.title='评论信息'
        sheet.append(['评论ID','ASIN','星级','评论时间','标题','内容','点赞','VP评论','Vine评论'])
        for number,asin,rating,title,body in ((1,self.asin,5,'Easy','Easy to clean'),
                (2,'B087654321',1,'Broken','Blade broke'),(3,'',5,'Great','Good')):
            sheet.append([f'USR12345678{number}',asin,rating,'2026-12-01',title,body,number,'是','否'])
        book.create_sheet('Note')
        book.save(self.export)
        book.close()

    def imported(self):
        wrapper=self.root/'user-source.json'
        import_user_source(self.export,self.report,self.asin,wrapper)
        return wrapper

    def analysis(self,source,asin):
        packet=make_packet(source,asin)
        packet_path=self.root/(asin+'-packet.json')
        packet_path.write_text(json.dumps(packet),encoding='utf-8')
        files=[]
        for kind,text in (('advantages','清洁方便'),('disadvantages','刀片损坏')):
            samples=packet['samples'][kind]
            result={'schema':packet['schema'],'asin':asin,'packet_digest':packet['packet_digest'],
                    'kind':kind,'reviewed_numbers':[r['number'] for r in samples],
                    'points':[{'text':text,'review_numbers':[1]}] if samples else [],
                    'evidence_scope':'all_matching_selected_reviews','no_supported_points_reason':'本批缺少评论源'}
            path=self.root/(asin+kind+'.json')
            path.write_text(json.dumps(result),encoding='utf-8')
            files.append(path)
        return packet,combine(packet_path,*files)

    def test_import_without_download_proof_preserves_parent_variants_and_raw_fields(self):
        wrapper=self.imported()
        source=read_export(wrapper,self.asin)
        self.assertEqual(3,source['review_count'])
        self.assertEqual('user_provided_review_export',source['source'])
        self.assertNotIn('download_evidence_file',source)
        self.assertEqual('B087654321',source['reviews'][1]['source_row_asin'])
        packet=make_packet(wrapper,self.asin)
        self.assertEqual({'blank_source_asin':1,'other_source_asin':0},packet['excluded_counts'])
        self.assertEqual(1,len(packet['samples']['advantages']))
        self.assertEqual(str(self.export),packet['source_evidence']['original_export_file'])

    def test_wrong_parent_and_known_other_family_rejected(self):
        with self.assertRaisesRegex(ValueError,'父子关系'):
            import_user_source(self.export,self.report,self.missing,self.root/'wrong.json')
        self.assertFalse((self.root/'wrong.json').exists())
        book=load_workbook(self.export)
        book['评论信息']['B3']=self.missing
        book.save(self.export)
        book.close()
        with self.assertRaisesRegex(ValueError,'其它父体'):
            self.imported()

    def test_original_source_and_product_mapping_hashes_revalidated(self):
        wrapper=self.imported()
        data=json.loads(wrapper.read_text(encoding='utf-8'))
        data['original_export_sha256']='0'*64
        wrapper.write_text(json.dumps(data),encoding='utf-8')
        with self.assertRaisesRegex(ValueError,'原始评论文件已变化'):
            read_export(wrapper,self.asin)
        data['original_export_sha256']=__import__('hashlib').sha256(self.export.read_bytes()).hexdigest()
        data['product_workbook_sha256']='0'*64
        wrapper.write_text(json.dumps(data),encoding='utf-8')
        with self.assertRaisesRegex(ValueError,'商品源已变化'):
            read_export(wrapper,self.asin)

    def test_annotations_only_append_three_columns_and_reject_original_tampering(self):
        source=self.imported()
        packet,analysis=self.analysis(source,self.asin)
        output=self.root/'含分析.xlsx'
        before=self.export.read_bytes()
        annotate_export(packet,analysis,output)
        original=read_export(source,self.asin)
        checked=read_export(output,self.asin,validated_source=original)
        self.assertEqual(original['headers']+['优点归纳','差评原因','分析说明'],checked['headers'])
        self.assertEqual(before,self.export.read_bytes())
        self.assertEqual('刀片损坏',checked['reviews'][1]['raw']['差评原因'])
        self.assertFalse(checked['reviews'][2]['raw']['分析说明'])
        book=load_workbook(output)
        book['评论信息']['F2']='Changed'
        book.save(output)
        book.close()
        with self.assertRaisesRegex(ValueError,'原始字段'):
            read_export(output,self.asin,validated_source=original)

    def test_rerun_preserves_native_parts_and_requires_explicit_partial_delivery(self):
        source=self.imported()
        _,analysis=self.analysis(source,self.asin)
        missing=self.root/'missing.json'
        save_missing_source(self.report,self.missing,missing)
        _,empty=self.analysis(missing,self.missing)
        output=self.root/'修正版.xlsx'
        before=self.report.read_bytes()
        summary='总结：本批存在缺源，已分析结果仅适用对应样本。\n改进方式：\n1. 改善刀片强度。'
        with self.assertRaisesRegex(ValueError,'缺少评论源'):
            rerun_batch(self.report,output,[analysis,empty],summary)
        self.assertFalse(output.exists())
        result=rerun_batch(self.report,output,[analysis,empty],summary,allow_missing_sources=True)
        self.assertEqual('partial_missing_sources',result['status'])
        self.assertEqual(before,self.report.read_bytes())
        self.assertEqual(3,validate_sources(output,[analysis,empty],allow_missing_sources=True)['reviews'])
        with self.assertRaisesRegex(ValueError,'未提供评论源'):
            validate_sources(output,[analysis,empty])
        with ZipFile(self.report) as old, ZipFile(output) as new:
            changed={n for n in old.namelist() if old.read(n)!=new.read(n)}
            self.assertTrue(changed.issubset({'xl/worksheets/sheet1.xml','xl/worksheets/sheet3.xml','xl/workbook.xml'}))
            self.assertEqual(old.read('xl/styles.xml'),new.read('xl/styles.xml'))
            self.assertEqual(old.read('xl/media/native-cell-image.bin'),new.read('xl/media/native-cell-image.bin'))
        book=load_workbook(output)
        self.addCleanup(book.close)
        self.assertEqual('未提供评论源（未分析）',book.active['D3'].value)
        self.assertEqual('刀片损坏（100%）',book.active['C4'].value)
        self.assertEqual(150,book.active.row_dimensions[3].height)
        self.assertEqual(30,book.active.column_dimensions['C'].width)
        self.assertEqual('thin',book.active['C3'].border.bottom.style)
        self.assertEqual(13,book['评价数据源'].max_column)
        with self.assertRaises(ValueError):
            rerun_batch(self.report,output,[analysis,empty],summary,allow_missing_sources=True)


if __name__=='__main__':
    unittest.main()
