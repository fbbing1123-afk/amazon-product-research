"""验证增补竞品的完整写入、防覆盖及旧评论和原生部件保护。"""
from copy import deepcopy
import hashlib
from pathlib import Path
import tempfile
import unittest
from zipfile import ZipFile

from PIL import Image
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment

from competitor_analysis.append_competitors import append_competitors
from competitor_analysis.merge_review_sources import merge_sources
from competitor_analysis.sellersprite_review_analysis import make_packet


class AppendCompetitorsTests(unittest.TestCase):
    def setUp(self):
        self.temp=tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root=Path(self.temp.name)
        self.old=['B012345678','B087654321']
        self.new='B011111111'
        self.analyses=[]
        for asin in [*self.old,self.new]:
            source=self.root/f'{asin}.xlsx'
            book=Workbook()
            sheet=book.active
            sheet.title=f'{asin}-Reviews(2)'
            sheet.append(['ASIN','标题','内容','VP评论','Vine Voice评论','星级','评论链接','评论时间','赞同数'])
            for number,stars in enumerate((5,1),1):
                sheet.append([asin,'标题','=1+1' if stars==1 else '使用方便','Y','',stars,
                    f'https://www.amazon.com/gp/customer-reviews/R{asin}{number}','2026-12-08',number])
                sheet.cell(number+1,3).data_type='s'
            book.save(source)
            book.close()
            packet=make_packet(source,asin)
            analysis={k:packet[k] for k in ('schema','asin','packet_digest','source_file','source_sha256')}
            analysis.update(advantages=[{'text':'使用方便','review_numbers':[1]}],
                disadvantages=[{'text':'配件缺失','review_numbers':[1]}])
            self.analyses.append(analysis)
        book=Workbook()
        sheet=book.active
        sheet.title='示例-竞品分析'
        sheet['A1']='竞品分析-US：'+'/'.join(self.old)
        sheet.merge_cells('A1:D1')
        labels={2:'产品图',3:'详情页链接',4:'月销量',5:'价格($)',6:'上架时间',7:'评分/评论数',8:'产品卖点',9:'对比维度',12:'评价分析',14:'总结及改进方式'}
        for row,label in labels.items(): sheet.cell(row,1,label)
        for row,label in {9:'尺寸',10:'材质',11:'随附配件',12:'优点',13:'缺点'}.items(): sheet.cell(row,2,label)
        for col,asin in enumerate(self.old,3):
            sheet.cell(3,col,f'https://www.amazon.com/dp/{asin}').hyperlink=f'https://www.amazon.com/dp/{asin}'
            for row in range(2,14):
                if row!=3: sheet.cell(row,col,f'原内容{row}')
                sheet.cell(row,col).alignment=Alignment(wrap_text=True)
                sheet.row_dimensions[row].height=100
            sheet.column_dimensions[chr(64+col)].width=30
        sheet['C6'].number_format=sheet['D6'].number_format='yyyy-mm-dd'
        sheet['C14']='总结：原来的问题。\n改进方式：\n1. 原建议。'
        sheet.merge_cells('A14:B14')
        sheet.merge_cells('C14:D14')
        book.create_sheet('保留数据')['A1']='不可改动'
        base=self.root/'base.xlsx'
        book.save(base)
        book.close()
        self.input=self.root/'input.xlsx'
        merge_sources(base,self.input,self.analyses[:2])
        with ZipFile(self.input,'a') as archive:
            archive.writestr('xl/drawings/opaque-original.xml',b'preserve-existing-native-object')
        image=self.root/'new.jpg'
        Image.new('RGB',(1200,1200),(210,180,130)).save(image)
        asset={'status':'ok','asin':self.new,'observed_asin':self.new,'page_url':f'https://www.amazon.com/dp/{self.new}',
            'image_url':'https://m.media-amazon.com/images/I/ObservedImage.jpg','image_path':str(image),
            'sha256':hashlib.sha256(image.read_bytes()).hexdigest(),'width':1200,'height':1200}
        self.payload={'products':[{'asin':self.new,'values':{'月销量':0,'价格($)':12.5,'上架时间':'2026-12-01',
            '评分/评论数':'4.1 / 20','产品卖点':'1. 口袋便携','尺寸':'2×3英寸；重1kg','材质':'金属','随附配件':'20张纸'},'main_image':asset}],
            'summary_actions':{'append_improvements':['新增建议。']},'summary_highlights':['新增建议']}
        self.output=self.root/'output.xlsx'

    def test_appends_with_comments_image_and_preserves_existing_parts(self):
        before=self.input.read_bytes()
        payload=deepcopy(self.payload)
        payload['products'].append(deepcopy(payload['products'][0]))
        result=append_competitors(self.input,self.output,payload,self.analyses[2:])
        self.assertEqual(before,self.input.read_bytes())
        self.assertEqual([self.new],result['duplicates_removed'])
        self.assertEqual(2,result['added_reviews'])
        book=load_workbook(self.output,rich_text=True)
        sheet=book['示例-竞品分析']
        self.assertEqual(0,sheet['E4'].value)
        self.assertEqual('2026-12-01',sheet['E6'].value.strftime('%Y-%m-%d'))
        self.assertIn('DISPIMG',sheet['E2'].value)
        self.assertEqual('配件缺失（100%）',sheet['E13'].value)
        self.assertEqual('2×3英寸\n重1kg',str(sheet['E9'].value))
        self.assertIn('2. 新增建议。',str(sheet['C14'].value))
        self.assertIn('C14:E14',sheet.merged_cells)
        self.assertEqual(30,sheet.column_dimensions['E'].width)
        source=book['评价数据源']
        self.assertEqual(7,source.max_row)
        self.assertEqual('s',source.cell(7,4).data_type)
        book.close()
        with ZipFile(self.input) as old,ZipFile(self.output) as new:
            self.assertEqual(old.read('xl/worksheets/sheet2.xml'),new.read('xl/worksheets/sheet2.xml'))
            self.assertEqual(old.read('xl/drawings/opaque-original.xml'),new.read('xl/drawings/opaque-original.xml'))

    def test_rejects_existing_asin_or_occupied_new_column_without_output(self):
        payload=deepcopy(self.payload)
        payload['products'][0]['asin']=self.old[0]
        payload['products'][0]['main_image'].update(asin=self.old[0],observed_asin=self.old[0],page_url=f'https://www.amazon.com/dp/{self.old[0]}')
        with self.assertRaisesRegex(ValueError,'已存在'):
            append_competitors(self.input,self.output,payload,self.analyses[:1])
        self.assertFalse(self.output.exists())
        book=load_workbook(self.input)
        book['示例-竞品分析']['E9']='用户的其它内容'
        occupied=self.root/'occupied.xlsx'
        book.save(occupied)
        book.close()
        with self.assertRaisesRegex(ValueError,'拒绝覆盖'):
            append_competitors(occupied,self.output,self.payload,self.analyses[2:])
        self.assertFalse(self.output.exists())

    def test_english_selling_points_are_rejected_before_output(self):
        original = self.input.read_bytes()
        for value in ('Stainless steel body', '清理方便\nStainless steel body',
                      ['清理方便\nStainless steel body'], '', None):
            with self.subTest(value=value):
                payload = deepcopy(self.payload)
                payload['products'][0]['values']['产品卖点'] = value
                with self.assertRaisesRegex(ValueError, '中文'):
                    append_competitors(self.input, self.output, payload, self.analyses[2:])
                self.assertFalse(self.output.exists())
                self.assertEqual(original, self.input.read_bytes())

    def test_chinese_selling_point_list_preserves_both_items(self):
        payload = deepcopy(self.payload)
        payload['products'][0]['values']['产品卖点'] = ['200Wh 电池', 'USB-C接口100W功率']
        append_competitors(self.input, self.output, payload, self.analyses[2:])
        book = load_workbook(self.output, rich_text=True)
        try:
            self.assertEqual(str(book['示例-竞品分析']['E8'].value),
                             '200Wh 电池\nUSB-C接口100W功率')
        finally:
            book.close()

    def test_changed_comment_source_and_existing_output_rejected(self):
        source=Path(self.analyses[2]['source_file'])
        with ZipFile(source,'a') as archive: archive.writestr('changed.txt',b'changed')
        with self.assertRaises(ValueError): append_competitors(self.input,self.output,self.payload,self.analyses[2:])
        self.assertFalse(self.output.exists())
        self.output.write_bytes(b'original-output')
        with self.assertRaisesRegex(ValueError,'独立工作簿'):
            append_competitors(self.input,self.output,self.payload,self.analyses[2:])
        self.assertEqual(b'original-output',self.output.read_bytes())

    def test_uk_append_updates_old_us_title_and_uses_uk_links(self):
        # 原报告标题仍是US，但已有详情页来自UK，增补时须统一更新。
        from competitor_analysis.annotate_review_export import worksheet_part
        with ZipFile(self.input) as archive:
            part=worksheet_part(archive,'示例-竞品分析')
            rel=part.rsplit('/',1)[0]+'/_rels/'+part.rsplit('/',1)[1]+'.rels'
            blobs={info.filename:(info,archive.read(info.filename)) for info in archive.infolist()}
        with ZipFile(self.input,'w') as archive:
            for name,(info,content) in blobs.items():
                if name in (part,rel):content=content.replace(b'www.amazon.com',b'www.amazon.co.uk')
                archive.writestr(info,content)
        payload=deepcopy(self.payload)
        payload['products'][0]['main_image']['page_url']=f'https://www.amazon.co.uk/dp/{self.new}'
        append_competitors(self.input,self.output,payload,self.analyses[2:])
        book=load_workbook(self.output,rich_text=True);sheet=book['示例-竞品分析']
        self.assertIn('竞品分析-UK',str(sheet['A1'].value))
        self.assertEqual(f'https://www.amazon.co.uk/dp/{self.new}',sheet['E3'].value)
        self.assertEqual(sheet['E3'].value,sheet['E3'].hyperlink.target)
        book.close()


if __name__=='__main__':
    unittest.main()
