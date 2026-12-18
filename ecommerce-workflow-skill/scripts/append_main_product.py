"""从卖家精灵商品导出表补充主商品，保留 AI 竞品表的原有图片和样式。"""
from __future__ import annotations

import argparse
from io import BytesIO
from pathlib import Path
import posixpath
import re
import sys
from uuid import uuid4
from xml.dom import minidom
from zipfile import ZipFile

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from PIL import Image

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'modules'))
from shared import cell_image_embedding as xml
from shared.source_images import download_image, worksheet


def read_product(path, asin):
    book = load_workbook(path, read_only=True, data_only=True)
    try:
        records = []
        for sheet in book:
            rows = sheet.iter_rows(values_only=True)
            headers = [str(x or '').strip() for x in next(rows, ())]
            if headers.count('ASIN') != 1:
                continue
            index = headers.index('ASIN')
            for row in rows:
                if str(row[index] or '').strip().upper() == asin:
                    records.append(dict(zip(headers, row)))
        if len(records) != 1:
            raise ValueError(f'商品导出中预期唯一主ASIN {asin}，实际匹配 {len(records)} 行')
        return records[0]
    finally:
        book.close()


def product_fields(product):
    price_header = next((key for key in product if key == '价格' or re.fullmatch(r'价格[(（].+[)）]', key)), None)
    price = product.get(price_header) if price_header else None
    if isinstance(price, (int, float)):
        unit = re.search(r'[(（](.*?)[)）]', price_header or '')
        price = (unit.group(1) if unit else '') + f'{price:.2f}'
    return {
        'ASIN': product['ASIN'], '品牌': product.get('品牌'), '品牌链接': product.get('品牌链接'),
        '父ASIN': product.get('父ASIN'), '核心产品名': product.get('商品标题'),
        '月销量': product.get('月销量'), '价格': price, '评分数': product.get('评分数'),
        '评分': product.get('评分'), '标签': '主商品',
        '关键特征概括': ' | '.join(str(product[key]) for key in ('亮点', '详细参数') if product.get(key)),
        '上架时间': product.get('上架时间'),
    }


def add_relationship(doc, kind, target, external=False):
    root = doc.documentElement
    existing = {node.getAttribute('Id') for node in xml._all(doc, xml.REL, 'Relationship')}
    index = 1
    while f'rId{index}' in existing:
        index += 1
    rid = f'rId{index}'
    attrs = {'Id': rid, 'Type': f'{xml.OFFICE}/{kind}', 'Target': target}
    if external:
        attrs['TargetMode'] = 'External'
    xml._add(root, xml.REL, 'Relationship', attrs)
    return rid


def set_cell(cell, value):
    while cell.firstChild:
        cell.removeChild(cell.firstChild)
    if cell.hasAttribute('t'):
        cell.removeAttribute('t')
    if value is None or value == '':
        return
    if isinstance(value, (int, float)):
        xml._add(cell, xml.MAIN, 'v', text=value)
    else:
        cell.setAttribute('t', 'inlineStr')
        inline = xml._add(cell, xml.MAIN, 'is')
        xml._add(inline, xml.MAIN, 't', text=value)


def mark_main_row_red(styles, row):
    # 克隆现有字体和单元格样式，仅修改颜色，保留原有对齐、字号和链接下划线。
    fonts = xml._all(styles, xml.MAIN, 'fonts')[0]
    cell_formats = xml._all(styles, xml.MAIN, 'cellXfs')[0]
    font_nodes = xml._children(fonts, xml.MAIN, 'font')
    format_nodes = xml._children(cell_formats, xml.MAIN, 'xf')
    red_fonts = {}
    red_formats = {}
    for cell in xml._children(row, xml.MAIN, 'c'):
        style_index = int(cell.getAttribute('s') or '0')
        if style_index not in red_formats:
            style = format_nodes[style_index].cloneNode(deep=True)
            font_index = int(style.getAttribute('fontId') or '0')
            if font_index not in red_fonts:
                font = font_nodes[font_index].cloneNode(deep=True)
                for color in xml._children(font, xml.MAIN, 'color'):
                    font.removeChild(color)
                xml._add(font, xml.MAIN, 'color', {'rgb': 'FFFF0000'})
                red_fonts[font_index] = len(font_nodes) + len(red_fonts)
                fonts.appendChild(font)
            style.setAttribute('fontId', str(red_fonts[font_index]))
            style.setAttribute('applyFont', '1')
            red_formats[style_index] = len(format_nodes) + len(red_formats)
            cell_formats.appendChild(style)
        cell.setAttribute('s', str(red_formats[style_index]))
    fonts.setAttribute('count', str(len(font_nodes) + len(red_fonts)))
    cell_formats.setAttribute('count', str(len(format_nodes) + len(red_formats)))


def append_product(ai_file, export_file, asin, output):
    asin = asin.strip().upper()
    if not re.fullmatch(r'[A-Z0-9]{10}', asin):
        raise ValueError('主ASIN格式无效')
    if output.exists() or output.resolve() in (ai_file.resolve(), export_file.resolve()):
        raise ValueError('输出必须是新的文件')
    product = read_product(export_file, asin)
    values = product_fields(product)
    book = load_workbook(ai_file, read_only=True, data_only=True)
    try:
        sheet = book['Competitor Analysis']
        headers = list(next(sheet.values))
        if headers.count('ASIN') != 1 or any(name not in headers for name in values):
            raise ValueError('AI竞品表列结构不匹配')
        index = headers.index('ASIN')
        if any(str(row[index] or '').strip().upper() == asin for row in sheet.iter_rows(min_row=2, values_only=True)):
            raise ValueError('主ASIN已存在，无需重复追加')
    finally:
        book.close()

    # 复用现有图片下载及校验，统一为 JPEG，沿用原表图片尺寸和锚点。
    payload = download_image(str(product.get('商品主图') or ''))
    picture = BytesIO()
    with Image.open(BytesIO(payload)) as img:
        img.convert('RGB').save(picture, format='JPEG', quality=95)

    with ZipFile(ai_file) as original:
        sheet_part = worksheet(original, 'Competitor Analysis')
        sheet_doc = minidom.parseString(original.read(sheet_part))
        sheet_data = xml._all(sheet_doc, xml.MAIN, 'sheetData')[0]
        last_row = xml._children(sheet_data, xml.MAIN, 'row')[-1]
        row_number = int(last_row.getAttribute('r')) + 1
        new_row = last_row.cloneNode(deep=True)
        new_row.setAttribute('r', str(row_number))
        for column, cell in enumerate(xml._children(new_row, xml.MAIN, 'c')):
            cell.setAttribute('r', get_column_letter(column + 1) + str(row_number))
            set_cell(cell, values.get(headers[column]))
        styles_part = 'xl/styles.xml'
        styles_doc = minidom.parseString(original.read(styles_part))
        mark_main_row_red(styles_doc, new_row)
        sheet_data.appendChild(new_row)
        dimension = xml._all(sheet_doc, xml.MAIN, 'dimension')[0]
        dimension.setAttribute('ref', f'A1:{get_column_letter(len(headers))}{row_number}')
        for node in xml._all(sheet_doc, xml.MAIN, 'autoFilter'):
            node.setAttribute('ref', f'A1:{get_column_letter(len(headers))}{row_number}')

        sheet_rel_part = xml._rels(sheet_part)
        sheet_rels = minidom.parseString(original.read(sheet_rel_part))
        hyperlinks = xml._all(sheet_doc, xml.MAIN, 'hyperlinks')[0]
        for label, target in [('ASIN', product.get('商品详情页链接')), ('品牌链接', product.get('品牌链接'))]:
            if target:
                rid = add_relationship(sheet_rels, 'hyperlink', target, external=True)
                link = xml._add(hyperlinks, xml.MAIN, 'hyperlink', {'ref': get_column_letter(headers.index(label)+1) + str(row_number)})
                link.setAttributeNS(xml.OFFICE, 'r:id', rid)

        drawing_id = xml._all(sheet_doc, xml.MAIN, 'drawing')[0].getAttributeNS(xml.OFFICE, 'id')
        rel = next(n for n in xml._all(sheet_rels, xml.REL, 'Relationship') if n.getAttribute('Id') == drawing_id)
        drawing_part = xml._resolve(sheet_part, rel.getAttribute('Target'))
        draw = minidom.parseString(original.read(drawing_part))
        draw_rel_part = xml._rels(drawing_part)
        draw_rels = minidom.parseString(original.read(draw_rel_part))
        previous = xml._children(draw.documentElement, xml.XDR, 'oneCellAnchor')[-1]
        anchor = previous.cloneNode(deep=True)
        marker = xml._all(anchor, xml.XDR, 'row')[0]
        marker.firstChild.data = str(row_number - 1)
        properties = xml._all(anchor, xml.XDR, 'cNvPr')[0]
        picture_id = max(int(x.getAttribute('id')) for x in xml._all(draw, xml.XDR, 'cNvPr')) + 1
        properties.setAttribute('id', str(picture_id))
        properties.setAttribute('name', f'主商品 {asin}')
        # 去除克隆的创建ID，避免新旧图片标识重复。
        for node in list(xml._all(properties, xml.ART, 'extLst')):
            node.parentNode.removeChild(node)
        media_part = f'xl/media/main-{asin}-{uuid4().hex[:8]}.jpeg'
        rid = add_relationship(draw_rels, 'image', posixpath.relpath(media_part, posixpath.dirname(drawing_part)))
        xml._all(anchor, xml.ART, 'blip')[0].setAttributeNS(xml.OFFICE, 'r:embed', rid)
        draw.documentElement.appendChild(anchor)

        updates = {sheet_part: sheet_doc.toxml(encoding='UTF-8'), sheet_rel_part: sheet_rels.toxml(encoding='UTF-8'),
                   drawing_part: draw.toxml(encoding='UTF-8'), draw_rel_part: draw_rels.toxml(encoding='UTF-8'),
                   styles_part: styles_doc.toxml(encoding='UTF-8')}
        output.parent.mkdir(parents=True, exist_ok=True)
        with ZipFile(output, 'x') as result:
            for info in original.infolist():
                result.writestr(info, updates.get(info.filename, original.read(info.filename)))
            result.writestr(media_part, picture.getvalue())

    with ZipFile(output) as result:
        if result.testzip() is not None:
            raise ValueError('补充后的文件存在损坏部件')
    return row_number


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--ai-export', type=Path, required=True)
    parser.add_argument('--product-export', type=Path, required=True)
    parser.add_argument('--asin', required=True)
    parser.add_argument('--output', type=Path, required=True)
    args = parser.parse_args()
    number = append_product(args.ai_export, args.product_export, args.asin, args.output)
    print(f'主商品已补充至第 {number} 行：{args.output}')
