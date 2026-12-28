"""向已有报告增补竞品，复用格式、追加评论并自动嵌图，全程不操作桌面界面。"""
from __future__ import annotations

import argparse
from copy import copy
from datetime import date, datetime, time
import hashlib
import json
from pathlib import Path
import posixpath
import re
import sys
import tempfile
from xml.dom import minidom
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from openpyxl import load_workbook
from openpyxl.cell.rich_text import CellRichText
from openpyxl.cell.cell import MergedCell
from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.utils.datetime import to_excel

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from competitor_analysis.annotate_review_export import HEADERS, annotation_rows, children, element, worksheet_part
from competitor_analysis.collect_product_images import validate_asset
from competitor_analysis.merge_review_sources import sheet_xml, verify_analysis
from competitor_analysis.populate_basics import comparison_rich_text, find_label_row
from competitor_analysis.refresh_product_images import refresh_product_images
from competitor_analysis.review_mentions import report_points
from competitor_analysis.update_competitor_summary import apply_actions, summary_cell
from product_research.scripts.fill_market_narrative import write_rich_text
from review_research.download_sellersprite_reviews import read_export
from shared.product_identity import product_asin as asin_from_input, product_url, title_for_site
from shared.report_site import resolve_report_site
from shared.cell_image_embedding import embed_final_images
from shared.selling_points import normalize_selling_points, validate_chinese_selling_points

MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
OFFICE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'


def _text(value):
    return '' if value is None else str(value)


def _cell_value(cell, value, rich=False):
    """只替换单元格内容，不重写其样式或所在工作簿。"""
    for node in list(cell.childNodes):
        cell.removeChild(node)
    if type(value) in (int, float):
        cell.setAttribute('t', 'n')
        node = element(cell, 'v')
        node.appendChild(cell.ownerDocument.createTextNode(str(value)))
    else:
        cell.setAttribute('t', 'inlineStr')
        if not isinstance(value,CellRichText):
            value = comparison_rich_text(_text(value)) if rich else _text(value)
        if isinstance(value, CellRichText):
            node = cell.ownerDocument.importNode(minidom.parseString(ET.tostring(value.to_tree())).documentElement, True)
        else:
            node = element(cell, 'is')
            text = element(node, 't', {'xml:space': 'preserve'})
            text.appendChild(cell.ownerDocument.createTextNode(value))
            node.appendChild(text)
    cell.appendChild(node)


def _column(address):
    return column_index_from_string(re.match(r'[A-Z]+', address)[0])


def _insert_cell(row, cell):
    following = next((n for n in children(row, 'c') if _column(n.getAttribute('r')) > _column(cell.getAttribute('r'))), None)
    row.insertBefore(cell, following) if following else row.appendChild(cell)


def _rels_part(part):
    return posixpath.join(posixpath.dirname(part), '_rels', posixpath.basename(part) + '.rels')


def _set_widths(document, first, last, template_column):
    """仅为新增产品列复制末款宽度，保留其它列及原来的分组属性。"""
    cols = document.getElementsByTagNameNS(MAIN, 'cols')
    if not cols:
        raise ValueError('缺少可复用的产品列宽')
    cols = cols[0]
    original = list(children(cols, 'col'))
    template = next((c for c in original if int(c.getAttribute('min')) <= template_column <= int(c.getAttribute('max'))), None)
    if template is None:
        raise ValueError('找不到末款产品的列宽定义')
    replacements = []
    for col in original:
        low, high = int(col.getAttribute('min')), int(col.getAttribute('max'))
        if high < first or low > last:
            replacements.append(col.cloneNode(True))
            continue
        for start, end in ((low, first - 1), (last + 1, high)):
            if low <= start <= end <= high:
                fragment = col.cloneNode(True)
                fragment.setAttribute('min', str(start))
                fragment.setAttribute('max', str(end))
                replacements.append(fragment)
    extra = template.cloneNode(True)
    extra.setAttribute('min', str(first))
    extra.setAttribute('max', str(last))
    replacements.append(extra)
    for col in original:
        cols.removeChild(col)
    for col in sorted(replacements, key=lambda c: int(c.getAttribute('min'))):
        cols.appendChild(col)


def _append_review_rows(archive, book, analyses, patches):
    """原评论逐行保留，新增评论只依据本批通过指纹校验的分析追加。"""
    sheet = book['评价数据源']
    headers = [c.value for c in sheet[1]]
    if headers[0] != '分析商品 ASIN' or headers[-3:] != HEADERS:
        raise ValueError('评价数据源不是当前三列分析格式，不能猜测列的含义')
    records, counts = [], {}
    for asin, analysis in analyses.items():
        packet, checked = verify_analysis(analysis)
        if packet.get('review_availability') in ('no_download_entry', 'no_public_reviews'):
            counts[asin] = 0
            continue
        source = read_export(Path(packet['source_file']), asin)
        if set(source['headers']) != set(headers[1:-3]):
            raise ValueError(f'{asin}与原评论字段不同，需要先按字段适配；原报告未改动')
        notes = annotation_rows(packet, checked, source)
        records.extend([[asin, *[r['raw'].get(h) for h in headers[1:-3]], *notes[r['source_row']]] for r in source['reviews']])
        counts[asin] = source['review_count']
    if not records:
        return records, counts
    offset = sheet.max_row - 1
    part = worksheet_part(archive, sheet.title)
    document = minidom.parseString(archive.read(part))
    document.documentElement.setAttribute('xmlns:r', OFFICE)
    data = document.getElementsByTagNameNS(MAIN, 'sheetData')[0]
    cells = {c.getAttribute('r'): c for c in document.getElementsByTagNameNS(MAIN, 'c')}
    def style(address, fallback=0):
        return int(cells[address].getAttribute('s') or fallback) if address in cells else fallback
    link_column = next((i + 1 for i, h in enumerate(headers) if h in ('评论链接', '评论ID')), 1)
    fresh, fresh_rels = sheet_xml(headers, records, [style('A2'), style('A1'), style(f'{get_column_letter(link_column)}2')])
    added = minidom.parseString(fresh)
    def shift(address):
        return re.sub(r'\d+', lambda m: str(int(m[0]) + offset), address)
    for row in children(added.getElementsByTagNameNS(MAIN, 'sheetData')[0], 'row')[1:]:
        row = document.importNode(row, True)
        row.setAttribute('r', str(int(row.getAttribute('r')) + offset))
        for cell in children(row, 'c'):
            cell.setAttribute('r', shift(cell.getAttribute('r')))
        data.appendChild(row)
    for tag in ('dimension', 'autoFilter'):
        for node in document.getElementsByTagNameNS(MAIN, tag):
            node.setAttribute('ref', f'A1:{get_column_letter(len(headers))}{sheet.max_row + len(records)}')
    relpart = _rels_part(part)
    relations = minidom.parseString(archive.read(relpart)) if relpart in archive.namelist() else minidom.parseString(
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>')
    used = {r.getAttribute('Id') for r in children(relations.documentElement, 'Relationship')}
    mapping = {}
    for index, relation in enumerate(children(minidom.parseString(fresh_rels).documentElement, 'Relationship'), 1):
        rid = f'rIdAppendReview{index}'
        while rid in used:
            rid += 'x'
        used.add(rid)
        mapping[relation.getAttribute('Id')] = rid
        relation = relations.importNode(relation, True)
        relation.setAttribute('Id', rid)
        relations.documentElement.appendChild(relation)
    links = document.getElementsByTagNameNS(MAIN, 'hyperlinks')
    if links:
        links = links[0]
    else:
        links = element(document.documentElement, 'hyperlinks')
        before = next((n for n in document.documentElement.childNodes if n.nodeType == n.ELEMENT_NODE and n.localName in
            ('printOptions', 'pageMargins', 'pageSetup', 'headerFooter', 'drawing', 'extLst')), None)
        document.documentElement.insertBefore(links, before) if before else document.documentElement.appendChild(links)
    for link in added.getElementsByTagNameNS(MAIN, 'hyperlink'):
        link = document.importNode(link, True)
        link.setAttribute('ref', shift(link.getAttribute('ref')))
        link.setAttributeNS(OFFICE, 'r:id', mapping[link.getAttributeNS(OFFICE, 'id')])
        links.appendChild(link)
    patches.update({part: document.toxml(encoding='utf-8'), relpart: relations.toxml(encoding='utf-8')})
    return records, counts


def append_competitors(workbook, output, payload, analyses, *, embed=True,site=None):
    """增补完整竞品；所有验证成功后才发布输出，不重跑旧商品或桌面排版。"""
    workbook, output = Path(workbook), Path(output)
    if output.exists() or output.resolve() == workbook.resolve():
        raise ValueError('输出必须是不存在的独立工作簿')
    products = {}
    duplicates = []
    for product in payload['products']:
        asin = asin_from_input(product['asin'])
        if asin in products:
            if products[asin] != product:
                raise ValueError(f'{asin}重复且内容冲突')
            duplicates.append(asin)
        else:
            products[asin] = product
    if not products:
        raise ValueError('至少提供一个新增竞品')
    by_asin = {a['asin']: a for a in analyses}
    if len(by_asin) != len(analyses) or set(by_asin) != set(products):
        raise ValueError('必须提供每款新增竞品各一份评价分析，不传原有竞品旧分析')
    for asin, product in products.items():
        points = normalize_selling_points(product['values'].get('产品卖点'))
        validate_chinese_selling_points(points, asin)
        if not points:
            raise ValueError(f'{asin}缺少中文产品卖点或明确的缺失说明')
        validate_asset(product['main_image'], asin)
        _, by_asin[asin] = verify_analysis(by_asin[asin])
    book = load_workbook(workbook, rich_text=True)
    try:
        selected_site=resolve_report_site(book,site if site is not None else payload.get('site'))
        candidates = [s for s in book if s.title.strip().endswith('竞品分析')]
        if len(candidates) != 1 or '评价数据源' not in book.sheetnames:
            raise ValueError('增补入口需要已有竞品分析及唯一评价数据源的报告')
        sheet = candidates[0]
        link_row = find_label_row(sheet, '详情页链接')
        columns = {}
        for cell in sheet[link_row]:
            if not cell.value:
                continue
            try:
                asin = asin_from_input(str(cell.hyperlink.target if cell.hyperlink else cell.value))
            except ValueError:
                continue
            if asin in columns:
                raise ValueError('已有竞品列重复，不能猜测追加位置')
            columns[asin] = cell.column
        if not columns or set(columns) & set(products):
            raise ValueError('新增ASIN已存在，或详情链接没有可复用的产品列')
        template_column = max(columns.values())
        first, last = template_column + 1, template_column + len(products)
        if last > 16384:
            raise ValueError('新增列超过Excel列数上限')
        summary = summary_cell(sheet)
        new_summary = apply_actions(str(summary.value), payload.get('summary_actions', {}))
        values = {}
        for index, (asin, product) in enumerate(products.items(), first):
            values[f'{get_column_letter(index)}{link_row}'] = product_url(asin,selected_site)
            for label, value in product['values'].items():
                if label == '产品卖点':
                    value = '\n'.join(normalize_selling_points(value))
                if label in ('优点', '缺点', '产品图', '详情页链接', '总结及改进方式'):
                    raise ValueError('图片、评价及总评由来源校验结果生成，不能在values里覆盖')
                # 不同币种的价格行按现有模板标签定位，不把英镑表当成美元表。
                if label in ('价格($)','价格(£)','价格(€)','价格(CA$)','价格'):
                    price_cells=[c for row in sheet.iter_rows(min_col=1,max_col=2) for c in row
                                 if str(c.value or '').strip() in ('价格($)','价格(£)','价格(€)','价格(CA$)','价格')]
                    if len(price_cells)!=1:raise ValueError('价格标签不唯一')
                    row=price_cells[0].row
                else:row = find_label_row(sheet, label)
                if label == '上架时间' and value is not None:
                    value = to_excel(datetime.combine(value, time()) if isinstance(value, date) else datetime.fromisoformat(value), book.epoch)
                values[f'{get_column_letter(index)}{row}'] = value
            for label, kind in (('优点', 'advantages'), ('缺点', 'disadvantages')):
                values[f'{get_column_letter(index)}{find_label_row(sheet,label)}'] = '\n'.join(report_points(by_asin[asin],kind))
            required = ('月销量', '上架时间', '产品卖点')
            if any(str(sheet.cell(r,c).value or '').strip()=='品牌' for r in range(1,sheet.max_row+1) for c in (1,2)):
                required=(*required,'品牌')
            if any(label not in product['values'] for label in required):
                raise ValueError(f'{asin}缺少基础字段')
            if not set(product['values']).intersection(('价格($)','价格(£)','价格(€)','价格(CA$)','价格')):
                raise ValueError(f'{asin}缺少价格字段')
            if not any(label in product['values'] for label in ('评分/评论数', '评分/评分数')):
                raise ValueError(f'{asin}缺少评分及评论数')
            dimensions = [str(sheet.cell(r,2).value) for r in range(find_label_row(sheet,'对比维度'),find_label_row(sheet,'优点')) if sheet.cell(r,2).value]
            if any(label not in product['values'] for label in dimensions):
                raise ValueError(f'{asin}缺少当前报告已有的对比维度')
        for row in range(1,summary.row+1):
            for col in range(first,last+1):
                if sheet.cell(row,col).value is not None or sheet.cell(row,col).hyperlink:
                    raise ValueError(f'新增区域{sheet.cell(row,col).coordinate}已有内容，拒绝覆盖')
        for area in sheet.merged_cells.ranges:
            if area.max_col >= first and area.min_col <= last and area.min_row <= summary.row:
                raise ValueError('新增区域已有合并，不能覆盖')
        with ZipFile(workbook) as archive:
            part = worksheet_part(archive,sheet.title)
            document = minidom.parseString(archive.read(part))
            document.documentElement.setAttribute('xmlns:r', OFFICE)
            cells = {c.getAttribute('r'):c for c in document.getElementsByTagNameNS(MAIN,'c')}
            rows = {int(r.getAttribute('r')):r for r in document.getElementsByTagNameNS(MAIN,'row')}
            for col in range(first,last+1):
                for row in range(1,summary.row+1):
                    source_address = f'{get_column_letter(template_column)}{row}'
                    address = f'{get_column_letter(col)}{row}'
                    if address in cells:
                        rows[row].removeChild(cells[address])
                    cell = cells[source_address].cloneNode(True) if source_address in cells else element(rows[row],'c')
                    cell.setAttribute('r',address)
                    _cell_value(cell,values.get(address,''),rich=row>link_row and row<find_label_row(sheet,'优点'))
                    _insert_cell(rows[row],cell)
            # 复制末款纵向评价合并，扩展标题和总评，不改原有行高。
            merges = document.getElementsByTagNameNS(MAIN,'mergeCells')[0]
            for merge in list(children(merges,'mergeCell')):
                ref = merge.getAttribute('ref')
                area = next(a for a in sheet.merged_cells.ranges if a.coord == ref)
                if area.max_col == template_column and area.min_col == template_column and area.min_row > 1:
                    for col in range(first,last+1):
                        letter=get_column_letter(col)
                        merges.appendChild(element(merges,'mergeCell',{'ref':f'{letter}{area.min_row}:{letter}{area.max_row}'}))
                elif area.max_col == template_column and area.min_row in (1,summary.row):
                    merge.setAttribute('ref',ref.rsplit(':',1)[0]+f':{get_column_letter(last)}{area.max_row}')
            merges.setAttribute('count',str(len(children(merges,'mergeCell'))))
            _set_widths(document,first,last,template_column)
            updated_title=title_for_site(sheet['A1'].value,selected_site)
            if isinstance(updated_title,CellRichText):updated_title.append('/'+'/'.join(products))
            else:updated_title=str(updated_title)+'/'+'/'.join(products)
            _cell_value(cells['A1'],updated_title)
            styles=minidom.parseString(archive.read('xl/styles.xml'))
            formats=children(children(styles.documentElement,'cellXfs')[0],'xf')
            fonts=children(children(styles.documentElement,'fonts')[0],'font')
            target=cells[summary.coordinate]
            font=fonts[int(formats[int(target.getAttribute('s') or 0)].getAttribute('fontId') or 0)].cloneNode(True)
            for node in children(font,'color'):
                font.removeChild(node)
            font.appendChild(element(font,'color',{'rgb':'FF000000'}))
            for node in list(target.childNodes): target.removeChild(node)
            target.setAttribute('t','inlineStr')
            write_rich_text(target,new_summary,payload.get('summary_highlights',[]),font)
            relpart=_rels_part(part)
            relations=minidom.parseString(archive.read(relpart))
            used={r.getAttribute('Id') for r in children(relations.documentElement,'Relationship')}
            links=document.getElementsByTagNameNS(MAIN,'hyperlinks')[0]
            for col,asin in enumerate(products,first):
                rid='rIdAppend'+asin
                while rid in used: rid+='x'
                used.add(rid)
                relations.documentElement.appendChild(element(relations.documentElement,'Relationship',{'Id':rid,
                    'Type':OFFICE+'/hyperlink','TargetMode':'External','Target':product_url(asin,selected_site)}))
                link=element(links,'hyperlink',{'ref':f'{get_column_letter(col)}{link_row}'})
                link.setAttributeNS(OFFICE,'r:id',rid)
                links.appendChild(link)
            patches={part:document.toxml(encoding='utf-8'),relpart:relations.toxml(encoding='utf-8')}
            records,counts=_append_review_rows(archive,book,{a:by_asin[a] for a in products},patches)
            output.parent.mkdir(parents=True,exist_ok=True)
            with tempfile.TemporaryDirectory(dir=output.parent) as temporary:
                temporary=Path(temporary)
                staged=temporary/'01-appended.xlsx'
                with ZipFile(staged,'w') as destination:
                    for info in archive.infolist(): destination.writestr(copy(info),patches.get(info.filename,archive.read(info.filename)))
                    for path,value in patches.items():
                        if path not in archive.namelist(): destination.writestr(path,value)
                image_output=temporary/'02-images.xlsx'
                refresh_product_images(staged,image_output,{a:p['main_image'] for a,p in products.items()},allow_partial=True)
                final=temporary/'03-final.xlsx'
                embedding=embed_final_images(image_output,final) if embed else None
                if not embed: final=image_output
                # 一次对照原有内容和新增内容；不读取或迁移旧分析指纹。
                result=load_workbook(final,rich_text=True)
                try:
                    changed=result[sheet.title]
                    if str(changed['A1'].value)!=str(updated_title):raise ValueError('竞品标题站点或ASIN回读不一致')
                    converted={entry['cell'] for entry in (embedding or {}).get('images',[]) if entry['sheet']==sheet.title}
                    for address,value in values.items():
                        actual=changed[address].value
                        if isinstance(actual, (date, datetime)):
                            actual = to_excel(actual, book.epoch)
                        # 规格格式化会把分号变为换行，保存验收应比较实际写入的规范文本。
                        row_number=int(re.search(r'\d+$',address)[0])
                        expected=(comparison_rich_text(value) if isinstance(value,str)
                                  and link_row<row_number<find_label_row(sheet,'优点') else value)
                        if _text(actual)!=_text(expected): raise ValueError(f'{address}新增内容回读不一致')
                    for row in sheet.iter_rows():
                        for cell in row:
                            if cell.column<=template_column and cell.coordinate not in ('A1',summary.coordinate):
                                content_changed=_text(changed[cell.coordinate].value)!=_text(cell.value)
                                # 合并区扩宽后读取器会重新合成旧末端的虚拟边框，不能当成实际样式被改写。
                                style_changed=not isinstance(cell,MergedCell) and changed[cell.coordinate].style_id!=cell.style_id
                                if (content_changed and cell.coordinate not in converted) or style_changed:
                                    raise ValueError(f'{cell.coordinate}原竞品内容或样式改变')
                    if {i:dict(d) for i,d in changed.row_dimensions.items()}!={i:dict(d) for i,d in sheet.row_dimensions.items()}:
                        raise ValueError('原竞品行高或行属性改变')
                    expected_merges={a.coord for a in sheet.merged_cells.ranges}
                    for area in sheet.merged_cells.ranges:
                        if area.max_col==template_column and area.min_row in (1,summary.row):
                            expected_merges.discard(area.coord)
                            expected_merges.add(area.coord.rsplit(':',1)[0]+f':{get_column_letter(last)}{area.max_row}')
                        elif area.min_col==area.max_col==template_column and area.min_row>1:
                            expected_merges.update(f'{get_column_letter(c)}{area.min_row}:{get_column_letter(c)}{area.max_row}' for c in range(first,last+1))
                    if {a.coord for a in changed.merged_cells.ranges}!=expected_merges:
                        raise ValueError('合并范围与追加布局不一致')
                    old_source=book['评价数据源']
                    new_source=result['评价数据源']
                    if new_source.max_row!=old_source.max_row+len(records): raise ValueError('评论总行数不一致')
                    for row in old_source.iter_rows():
                        for cell in row:
                            if _text(new_source[cell.coordinate].value)!=_text(cell.value): raise ValueError('原有评论被改变')
                    for row_number,record in enumerate(records,old_source.max_row+1):
                        if [_text(new_source.cell(row_number,c).value) for c in range(1,len(record)+1)]!=[_text(v) for v in record]:
                            raise ValueError('新增评论或分析列与原下载不一致')
                finally:
                    result.close()
                with ZipFile(final) as saved:
                    if saved.testzip(): raise ValueError('输出ZIP损坏')
                    if any(saved.read(n)!=archive.read(n) for n in archive.namelist() if n.startswith('xl/media/')):
                        raise ValueError('原图片媒体字节改变')
                final.replace(output)
    finally:
        book.close()
    return {'output':str(output.resolve()),'added_asins':list(products),'duplicates_removed':duplicates,
            'added_review_counts':counts,'added_reviews':len(records),'final_embedding':embedding,
            'sha256':hashlib.sha256(output.read_bytes()).hexdigest(),'validation_scope':'新增竞品及受影响的总评；原内容一次前后对照'}


def main():
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--workbook',type=Path,required=True)
    parser.add_argument('--output',type=Path,required=True)
    parser.add_argument('--content',type=Path,required=True)
    parser.add_argument('--analyses',type=Path,nargs='+',required=True)
    parser.add_argument('--manifest',type=Path)
    parser.add_argument('--site',help='用户指定站点，优先于内容JSON和源链接')
    args=parser.parse_args()
    if args.manifest and (args.manifest.exists() or args.manifest.resolve() in {p.resolve() for p in [args.workbook,args.output,args.content,*args.analyses]}):
        parser.error('清单必须是不存在的独立JSON文件')
    result=append_competitors(args.workbook,args.output,json.loads(args.content.read_text(encoding='utf-8')),
        [json.loads(p.read_text(encoding='utf-8')) for p in args.analyses],site=args.site)
    if args.manifest:
        args.manifest.parent.mkdir(parents=True,exist_ok=True)
        args.manifest.write_text(json.dumps(result,ensure_ascii=False,indent=2),encoding='utf-8')
    print(json.dumps({k:v for k,v in result.items() if k!='final_embedding'},ensure_ascii=False,indent=2))


if __name__=='__main__':
    main()
