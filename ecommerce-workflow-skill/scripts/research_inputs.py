"""把候选表或用户商品表按 ASIN 接入调研模板，分开维护三组商品。"""
from copy import copy
from datetime import datetime
from pathlib import Path
import re
from tempfile import TemporaryDirectory
from xml.dom import minidom
from zipfile import ZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.cell.rich_text import CellRichText
from openpyxl.styles import PatternFill
from openpyxl.utils import get_column_letter

from append_main_product import product_fields
from shared.asin_collection_links import collection_from_workbook
from shared.excel_inspect import SCREENED_SHEET
from shared.marketplaces import get_marketplace
from shared.product_identity import product_asin, product_url, site_from_product_url, title_for_site
from shared.source_images import (ASIN, DISPLAY_HEADERS, patch_source_images, scan_source_images,
                                  worksheet, relations)
from shared import cell_image_embedding as xml
from shared.source_columns import normalize_source_columns


def read_table(path, *, ai=False):
    """只认 ASIN 列，保留原顺序及异常行。相同父体下的不同 ASIN 互不替代。"""
    book = load_workbook(path, read_only=True, data_only=True)
    try:
        choices = []
        for sheet in book:
            if sheet.title.strip() == SCREENED_SHEET:
                continue
            if ai and sheet.title != 'Competitor Analysis':
                continue
            if any(word in sheet.title for word in ('评价', '评论')):
                continue
            rows = sheet.values
            headers = [str(h or '').strip() for h in next(rows, ())]
            if headers.count('ASIN') == 1:
                choices.append((sheet, headers, rows))
        if len(choices) != 1:
            raise ValueError(f'{path} 需要唯一含 ASIN 列的商品表')
        sheet, headers, rows = choices[0]
        # 只读单元格不带超链接，从原ZIP读取关系，避免丢失类目节点和品牌入口。
        with ZipFile(path) as archive:
            part = worksheet(archive, sheet.title)
            doc = minidom.parseString(archive.read(part))
            rels = relations(archive, part)
            links = {}
            for link in xml._all(doc, xml.MAIN, 'hyperlink'):
                relation = rels.get(link.getAttributeNS(xml.OFFICE, 'id'))
                target = relation.getAttribute('Target') if relation is not None else ''
                if target:
                    links[link.getAttribute('ref')] = target
        data, skipped = {}, []
        for index, row in enumerate(rows, 2):
            record = dict(zip(headers, row))
            asin = str(record.get('ASIN') or '').strip().upper()
            if not asin:
                continue
            if not ASIN.fullmatch(asin) or asin in data:
                skipped.append({'row': index, 'asin': asin, 'reason': '重复' if asin in data else '格式无效'})
                continue
            record['ASIN'] = asin
            record['_source_hyperlinks'] = {name: links[f'{get_column_letter(col)}{index}']
                                           for col, name in enumerate(headers, 1)
                                           if f'{get_column_letter(col)}{index}' in links}
            data[asin] = record
        if not data:
            raise ValueError('没有有效的商品 ASIN')
        if ai and not {'月销量', '价格'}.issubset(headers):
            raise ValueError('AI 竞品表缺少月销量或价格列')
        images = {}
        if set(headers).intersection(DISPLAY_HEADERS):
            scan, images = scan_source_images(path, skip_invalid=True)
            if scan['sheet'] != sheet.title:
                raise ValueError('图片与商品不在同一张表')
        return data, images, skipped
    finally:
        book.close()


def combine(main, raw, details, site):
    """以原始名单为边界，明细只补字段。真实零销量不被候选表覆盖。"""
    result = {}
    for asin in dict.fromkeys(([main] if main else []) + list(raw)):
        candidate = raw.get(asin, {})
        item = details.get(asin, {})
        record = {**candidate, **{k: v for k, v in item.items() if v not in (None, '')}}
        link = record.get('商品详情页链接')
        if link and (site_from_product_url(link) != site or product_asin(link) != asin):
            raise ValueError(f'{asin} 的商品链接与站点或 ASIN 不匹配')
        record.update({'ASIN': asin, '商品详情页链接': product_url(asin, site)})
        if not record.get('商品标题'):
            record['商品标题'] = record.get('核心产品名')
        if not record.get('亮点'):
            record['亮点'] = record.get('关键特征概括')
        result[asin] = record
    return result


def put(cell, value):
    # 表格中的商品文案一律作为文本，避免以等号开头时被解释成公式。
    cell.value = value
    if isinstance(value, str):
        cell.data_type = 's'


def save_with_images(book, output, images):
    """在副本里按新行号绑定原图，缺图仍交给原有的图片检查阶段。"""
    with TemporaryDirectory(dir=output.parent) as folder:
        raw = Path(folder) / 'raw.xlsx'
        ready = Path(folder) / 'ready.xlsx'
        book.save(raw)
        title = next(s.title for s in book if s.title.strip() != SCREENED_SHEET and any(str(c.value or '').strip().upper() == 'ASIN' for c in s[1]))
        book.close()
        ordered = normalize_source_columns(raw, Path(folder) / 'ordered.xlsx', sheet_name=title)
        patch_source_images(Path(ordered['workbook']), ready, images)
        ready.replace(output)


def mark_product_row(row, asin, main, keywords=(), competitors=()):
    """主款红字优先，其次为竞品橙底、反查黄底。清除模板示例底色。"""
    fill = PatternFill()
    if asin == main:
        for cell in row:
            font = copy(cell.font)
            font.color = 'FFFF0000'
            cell.font = font
    elif asin in competitors:
        fill = PatternFill('solid', fgColor='FFFFA500')
    elif asin in keywords:
        fill = PatternFill('solid', fgColor='FFFFFF00')
    for cell in row:
        cell.fill = fill


def write_candidates(raw, products, images, output, *, main=None):
    """复用独立选款模块的表结构。评分依据沿用 AI 导出，缺失时使用商品明细。"""
    book = Workbook()
    sheet = book.active
    sheet.title = 'Competitor Analysis'
    headers = ['图片', 'ASIN', '品牌', '品牌链接', '父ASIN', '核心产品名', '月销量', '价格',
               '评分数', '评分', '标签', '关键特征概括', '上架时间', '材质', '商品尺寸', '规格', '件数', '配件']
    sheet.append(headers)
    sheet.column_dimensions['A'].width = 18
    for index, (asin, record) in enumerate(products.items(), 2):
        source = raw.get(asin, {})
        fields = product_fields(record)
        for col, name in enumerate(headers[1:], 2):
            value = source.get(name)
            if name in ('ASIN', '品牌', '品牌链接', '父ASIN', '月销量', '价格', '评分数', '评分', '上架时间'):
                # 选款资格使用本批补齐后的实测字段，避免原表短横线掩盖已取得的星级或销量。
                value = fields.get(name, record.get(name))
            if value in (None, ''):
                value = fields.get(name, record.get(name))
            put(sheet.cell(index, col), value)
        if asin == main:
            mark_product_row(sheet[index], asin, main)
        sheet.row_dimensions[index].height = 90
    save_with_images(book, output, images)


def header_key(key):
    # 只去掉金额列的币种，重量和尺寸的原始值与换算值必须分开。
    from shared.marketplaces import MARKETPLACES
    currencies = {m.currency_symbol for m in MARKETPLACES.values()} | {m.currency_code for m in MARKETPLACES.values()} | {'￥'}
    return re.sub(r'[(（](?:' + '|'.join(re.escape(c) for c in currencies) + r')[）)]$', '', key.strip(), flags=re.I).lower()


def write_report(products, images, site, name, keywords, competitors, output, *, main=None):
    """只使用仓库内置模板，移除全部示例行和旧目标，两份名单分别写入。"""
    template = Path(__file__).resolve().parents[1] / 'assets' / '产品调研模板.xlsx'
    book = load_workbook(template, rich_text=True)
    market, comparison, source = book.worksheets
    prefix = re.sub(r'[\\/*?:\[\]]', '-', name).strip(" '")[:24]
    if not prefix:
        raise ValueError('产品名不能为空')
    for sheet, suffix in zip((market, comparison, source), ('市场调研', '竞品分析', '数据源')):
        sheet.title = f'{prefix}-{suffix}'
    market['A3'] = '●竞品关键词反查 ' + '/'.join(keywords)
    title = title_for_site(comparison['A1'].value, site)
    if isinstance(title, CellRichText) and re.fullmatch(r'[A-Z0-9/]+', str(title[-1])):
        title[-1] = '/'.join(competitors)
        comparison['A1'] = title
    else:
        comparison['A1'] = f'4. 竞品分析-{site}：' + '/'.join(competitors)
    styles = [copy(c._style) for c in source[2]]
    height = source.row_dimensions[2].height
    source.delete_rows(2, source.max_row - 1)
    for index in list(source.row_dimensions):
        if index > 1:
            del source.row_dimensions[index]
    source.auto_filter.filterColumn = []
    source.auto_filter.sortState = None
    currency = get_marketplace(site).currency_symbol
    headers = []
    for cell in source[1]:
        cell.value = cell.value.replace('($)', f'({currency})')
        headers.append(header_key(cell.value))
    for n, (asin, record) in enumerate(products.items(), 2):
        fields = {header_key(k): v for k, v in record.items() if k and v not in (None, '')}
        fields.update({'#': n - 1, '图片': None})
        hyperlinks = {header_key(k): v for k, v in record.get('_source_hyperlinks', {}).items()}
        if 'q&a数' not in fields:
            fields['q&a数'] = fields.get('q&a')
        source.row_dimensions[n].height = height
        for col, key in enumerate(headers, 1):
            cell = source.cell(n, col)
            cell._style = copy(styles[col - 1])
            value = fields.get(key)
            if key in ('月销量', '月销售额', '评分', '评分数', '上架时间', '价格') and isinstance(value, str):
                # 卖家精灵以短横线表示未披露。缺失计为空白，真实零值仍参与统计。
                value = value.strip()
                if value.upper() in ('', '-', '--', 'N/A', 'NA', '暂无数据'):
                    value = None
                elif key != '上架时间':
                    number = value.removeprefix(currency).strip()
                    if re.fullmatch(r'(?:\d+|\d{1,3}(?:,\d{3})+)(?:\.\d+)?', number):
                        value = float(number.replace(',', ''))
            if key == '上架时间' and isinstance(value, str):
                try:
                    value = datetime.fromisoformat(value)
                except ValueError:
                    pass
            put(cell, value)
            if key in hyperlinks:
                cell.hyperlink = hyperlinks[key]
        mark_product_row(source[n], asin, main, keywords, competitors)
    source.auto_filter.ref = f'A1:{get_column_letter(len(headers))}{len(products)+1}'
    save_with_images(book, output, images)
    if collection_from_workbook(output, site)['asins'] != list(products):
        raise ValueError('生成的市场样本与本批有效商品不一致')
