"""完整流程前检查商品源图片，只补缺图，按ZIP部件写入独立工作副本。"""
from __future__ import annotations

import argparse
import asyncio
from copy import copy
import hashlib
from io import BytesIO
import json
from pathlib import Path
import re
import shutil
import tempfile
from urllib.request import build_opener, HTTPRedirectHandler, Request
from xml.dom import minidom
from zipfile import ZipFile

from openpyxl import load_workbook
from openpyxl.utils.cell import get_column_letter
from PIL import Image

from shared.excel_inspect import SCREENED_SHEET
from shared.asin_collection_links import source_sheet, infer_workbook_site
from shared import cell_image_embedding as xml


DISPLAY_HEADERS = ('图片', '产品图片', '商品图片', '产品图', '主图', '商品主图')
URL_HEADERS = set(DISPLAY_HEADERS) | {'图片链接', '主图链接', '商品主图链接', '图片URL', '主图URL'}
IMAGE_FORMULA = re.compile(r'DISPIMG\(\s*"([^"]+)"', re.I)
ASIN = re.compile(r'[A-Z0-9]{10}')


def image_column(sheet):
    """优先展示图片列，避免把另存图片网址的商品主图列当作展示位置。"""
    for label in DISPLAY_HEADERS:
        matches = [c.column for c in sheet[1] if str(c.value or '').strip() == label]
        if len(matches) > 1:
            raise ValueError(f'商品源有多个{label}列，需先确定图片位置')
        if matches:
            return matches[0]
    raise ValueError('商品源缺少图片展示列，需增加“图片”表头；不自动移动现有数据列')


def picture_bytes(payload):
    """验证真实文件并保留JPEG/PNG原像素；其它格式只转PNG。"""
    if len(payload) > 25 * 1024 * 1024:
        raise ValueError('图片超过25MB')
    with Image.open(BytesIO(payload)) as picture:
        picture.load()
        if min(picture.size) < 20:
            raise ValueError('图片尺寸过小或是占位图')
        size = picture.size
        if picture.format in ('PNG', 'JPEG'):
            return payload, size, 'png' if picture.format == 'PNG' else 'jpg'
        buffer = BytesIO()
        picture.save(buffer, format='PNG')
        return buffer.getvalue(), size, 'png'


def relations(archive, owner):
    part = xml._rels(owner)
    if part not in archive.namelist():
        return {}
    doc = minidom.parseString(archive.read(part))
    return {n.getAttribute('Id'): n for n in xml._all(doc, xml.REL, 'Relationship')}


def worksheet(archive, title):
    book = minidom.parseString(archive.read('xl/workbook.xml'))
    rels = relations(archive, 'xl/workbook.xml')
    item = next(n for n in xml._all(book, xml.MAIN, 'sheet') if n.getAttribute('name') == title)
    return xml._resolve('xl/workbook.xml', rels[item.getAttributeNS(xml.OFFICE, 'id')].getAttribute('Target'))


def scan_source_images(path, *, skip_invalid=False):
    """逐商品核验图片关系和媒体，空公式、断链及损坏媒体不算已有图片。"""
    book = load_workbook(path, rich_text=True)
    try:
        try:
            sheet = source_sheet(book)
        except ValueError:
            # 独立卖家精灵导出常以US/UK命名，只接受唯一含ASIN及图片列的商品表。
            candidates = [s for s in book if s.title.strip() != SCREENED_SHEET and not any(w in s.title for w in ('评价', '评论'))
                          and any(str(c.value or '').strip().upper() == 'ASIN' for c in s[1])
                          and any(str(c.value or '').strip() in DISPLAY_HEADERS for c in s[1])]
            if len(candidates) != 1:
                raise ValueError('无法唯一确定商品图片数据源页')
            sheet = candidates[0]
        column = image_column(sheet)
        asin_columns = [c.column for c in sheet[1] if str(c.value or '').strip().upper() == 'ASIN']
        if len(asin_columns) != 1:
            raise ValueError('商品源必须有唯一ASIN列')
        url_columns = [c.column for c in sheet[1] if str(c.value or '').strip() in URL_HEADERS]
        rows = []
        for cells in sheet.iter_rows(min_row=2):
            asin = str(cells[asin_columns[0]-1].value or '').strip().upper()
            if not asin:
                continue
            if not ASIN.fullmatch(asin):
                # 仅在读取原始候选图时允许跳过已记录的无效行，成品检查仍严格校验。
                if skip_invalid:
                    continue
                raise ValueError(f'商品源第{cells[0].row}行ASIN无效')
            cell = cells[column-1]
            urls = []
            for col in url_columns:
                value = cells[col-1]
                urls.extend([str(value.value or ''), value.hyperlink.target if value.hyperlink else ''])
            rows.append({'asin': asin, 'row': cell.row, 'cell': cell.coordinate,
                         'value': str(cell.value or ''), 'urls': list(dict.fromkeys(u for u in urls if u.startswith('https://')))})
        title = sheet.title
    finally:
        book.close()
    payloads = {}
    with ZipFile(path) as archive:
        part = worksheet(archive, title)
        doc = minidom.parseString(archive.read(part))
        cells = {n.getAttribute('r'): n for n in xml._all(doc, xml.MAIN, 'c')}
        embedded = {}
        if xml.CELL_PART in archive.namelist():
            rels = relations(archive, xml.CELL_PART)
            images = minidom.parseString(archive.read(xml.CELL_PART))
            for pic in xml._all(images, xml.XDR, 'pic'):
                names, blips = xml._all(pic, xml.XDR, 'cNvPr'), xml._all(pic, xml.ART, 'blip')
                if names and blips:
                    relation = rels.get(blips[0].getAttributeNS(xml.OFFICE, 'embed'))
                    if relation and relation.getAttribute('TargetMode') != 'External':
                        embedded[names[0].getAttribute('name')] = xml._resolve(xml.CELL_PART, relation.getAttribute('Target'))
        floating = {}
        sheet_rels = relations(archive, part)
        for node in xml._all(doc, xml.MAIN, 'drawing'):
            relation = sheet_rels.get(node.getAttributeNS(xml.OFFICE, 'id'))
            if relation is None:
                continue
            drawing_part = xml._resolve(part, relation.getAttribute('Target'))
            if drawing_part not in archive.namelist():
                continue
            drawing = minidom.parseString(archive.read(drawing_part))
            drawing_rels = relations(archive, drawing_part)
            for anchor in xml._children(drawing.documentElement, xml.XDR, 'oneCellAnchor') + xml._children(drawing.documentElement, xml.XDR, 'twoCellAnchor'):
                markers, pics = xml._children(anchor, xml.XDR, 'from'), xml._children(anchor, xml.XDR, 'pic')
                if not markers or not pics:
                    continue
                row = int(xml._text(xml._children(markers[0], xml.XDR, 'row')[0])) + 1
                col = int(xml._text(xml._children(markers[0], xml.XDR, 'col')[0])) + 1
                blips = xml._all(pics[0], xml.ART, 'blip')
                rel = drawing_rels.get(blips[0].getAttributeNS(xml.OFFICE, 'embed')) if blips else None
                if rel is not None and rel.getAttribute('TargetMode') != 'External':
                    floating.setdefault(f'{get_column_letter(col)}{row}', []).append(xml._resolve(drawing_part, rel.getAttribute('Target')))
        for item in rows:
            match = IMAGE_FORMULA.search(item['value'])
            candidates = ([embedded.get(match[1])] if match else []) + floating.get(item['cell'], [])
            item['status'] = 'missing'
            for media in candidates:
                try:
                    payload, _, _ = picture_bytes(archive.read(media))
                except (KeyError, TypeError, OSError, ValueError):
                    continue
                item.update(status='present', media=media)
                payloads.setdefault(item['asin'], payload)
                break
            cell = cells.get(item['cell'])
            if item['status'] != 'present' and cell is not None and cell.hasAttribute('vm'):
                # 原生Excel富值图片需专用关系解析，不能当作空格覆盖其元数据。
                item.update(status='unsupported', error='原生Excel富值图片待核验，保留原格供AI处理')
    return {'sheet': title, 'column': column, 'part': part, 'products': rows,
            'missing': [r for r in rows if r['status'] != 'present']}, payloads


def validate_source_images(path):
    scan, _ = scan_source_images(path)
    if scan['missing']:
        raise ValueError('商品源图片未齐全：' + '、'.join(f"{r['asin']}({r['cell']})" for r in scan['missing']))
    return scan


def patch_source_images(source, output, assets):
    """只写缺图格及图片部件，其它单元格、媒体和布局保持原样。"""
    source, output = Path(source), Path(output)
    if source.resolve() == output.resolve() or output.exists():
        raise ValueError('补图必须使用尚不存在的独立输出文件')
    scan, _ = scan_source_images(source)
    targets = [r for r in scan['missing'] if r['asin'] in assets]
    if any(r['status'] == 'unsupported' for r in targets):
        raise ValueError('不能覆盖尚未核验的原生图片')
    output.parent.mkdir(parents=True, exist_ok=True)
    if not targets:
        shutil.copyfile(source, output)
        return {'output': str(output), 'filled': 0}
    changes = {}
    with ZipFile(source) as archive:
        sheet = minidom.parseString(archive.read(scan['part']))
        existing = {n.getAttribute('r'): n for n in xml._all(sheet, xml.MAIN, 'c')}
        cell_doc = minidom.parseString(archive.read(xml.CELL_PART)) if xml.CELL_PART in archive.namelist() else minidom.parseString(f'<etc:cellImages xmlns:etc="{xml.ETC}"/>')
        for prefix, ns in [('etc', xml.ETC), ('xdr', xml.XDR), ('a', xml.ART), ('r', xml.OFFICE)]:
            cell_doc.documentElement.setAttribute('xmlns:'+prefix, ns)
        rel_doc = minidom.parseString(archive.read(xml.CELL_RELS)) if xml.CELL_RELS in archive.namelist() else minidom.parseString(f'<Relationships xmlns="{xml.REL}"/>')
        used = {n.getAttribute('name') for n in xml._all(cell_doc, xml.XDR, 'cNvPr')}
        ids = {n.getAttribute('Id') for n in xml._all(rel_doc, xml.REL, 'Relationship')}
        pic_id = max([int(n.getAttribute('id') or 0) for n in xml._all(cell_doc, xml.XDR, 'cNvPr')] + [0])
        for index, item in enumerate(targets, 1):
            payload, size, ext = picture_bytes(assets[item['asin']])
            digest = hashlib.sha256(payload).hexdigest()
            media = f'xl/media/source-{item["asin"]}-{digest}.{ext}'
            if media in archive.namelist() and archive.read(media) != payload:
                raise ValueError('图片媒体路径冲突')
            changes[media] = payload
            name = f'ID_SOURCE_{item["asin"]}_{item["row"]}_{digest[:12]}'
            while name in used:
                name += '_N'
            used.add(name)
            rid = f'rIdSource{index}'
            while rid in ids:
                rid += 'N'
            ids.add(rid)
            pic_id += 1
            xml._add(rel_doc.documentElement, xml.REL, 'Relationship', {'Id': rid, 'Type': xml.OFFICE+'/image', 'Target': media.removeprefix('xl/')})
            xml._append_image(cell_doc.documentElement, name, rid, pic_id, size)
            cell = existing.get(item['cell'])
            if cell is not None:
                if item['value'] and not IMAGE_FORMULA.search(item['value']) and item['value'] not in item['urls'] and item['value'] not in ('--', '-', '暂无图片'):
                    raise ValueError(f'{item["cell"]}有非图片内容，不能覆盖')
                for child in list(cell.childNodes):
                    if child.nodeType == child.ELEMENT_NODE and child.localName in ('f', 'v', 'is'):
                        cell.removeChild(child)
            else:
                cell, _, _, _ = xml._cell(sheet, item['row'], scan['column'])
            if cell.hasAttribute('t'):
                cell.removeAttribute('t')
            xml._add(cell, xml.MAIN, 'f', text=f'_xlfn.DISPIMG("{name}",1)')
            xml._add(cell, xml.MAIN, 'v')
        changes[scan['part']] = sheet.toxml(encoding='utf-8')
        changes[xml.CELL_PART] = cell_doc.toxml(encoding='utf-8')
        changes[xml.CELL_RELS] = rel_doc.toxml(encoding='utf-8')
        # 对应缺图若原为断链浮动图，移除其失效锚点，避免最终嵌图再次读取坏媒体。
        positions = {(r['row']-1, scan['column']-1) for r in targets}
        for node in xml._all(sheet, xml.MAIN, 'drawing'):
            relation = relations(archive, scan['part']).get(node.getAttributeNS(xml.OFFICE, 'id'))
            if relation is None:
                continue
            drawing_part = xml._resolve(scan['part'], relation.getAttribute('Target'))
            if drawing_part not in archive.namelist():
                continue
            drawing = minidom.parseString(archive.read(drawing_part))
            changed = False
            for anchor in list(drawing.documentElement.childNodes):
                if anchor.nodeType != anchor.ELEMENT_NODE or not xml._children(anchor, xml.XDR, 'pic'):
                    continue
                markers = xml._children(anchor, xml.XDR, 'from')
                if not markers:
                    continue
                position = tuple(int(xml._text(xml._children(markers[0], xml.XDR, k)[0])) for k in ('row', 'col'))
                if position in positions:
                    drawing.documentElement.removeChild(anchor)
                    changed = True
            if changed:
                changes[drawing_part] = drawing.toxml(encoding='utf-8')
        book_rels = minidom.parseString(archive.read('xl/_rels/workbook.xml.rels'))
        if not any(n.getAttribute('Type') == xml.CELL_REL for n in xml._all(book_rels, xml.REL, 'Relationship')):
            used_ids = {n.getAttribute('Id') for n in xml._all(book_rels, xml.REL, 'Relationship')}
            rid = 'rIdSourceImages'
            while rid in used_ids:
                rid += 'N'
            xml._add(book_rels.documentElement, xml.REL, 'Relationship', {'Id': rid, 'Type': xml.CELL_REL, 'Target': 'cellimages.xml'})
            changes['xl/_rels/workbook.xml.rels'] = book_rels.toxml(encoding='utf-8')
        types = minidom.parseString(archive.read('[Content_Types].xml'))
        for part, kind in [(xml.CELL_PART, xml.CELL_TYPE)] + [(m, 'image/jpeg' if m.endswith('.jpg') else 'image/png') for m in changes if m.startswith('xl/media/')]:
            if not any(n.getAttribute('PartName') == '/'+part for n in xml._all(types, xml.CONTENT, 'Override')):
                xml._add(types.documentElement, xml.CONTENT, 'Override', {'PartName': '/'+part, 'ContentType': kind})
        changes['[Content_Types].xml'] = types.toxml(encoding='utf-8')
        with tempfile.NamedTemporaryFile(dir=output.parent, suffix='.xlsx', delete=False) as handle:
            staged = Path(handle.name)
        try:
            with ZipFile(staged, 'w') as destination:
                for info in archive.infolist():
                    destination.writestr(copy(info), changes.get(info.filename, archive.read(info.filename)))
                for part, payload in changes.items():
                    if part not in archive.namelist():
                        destination.writestr(part, payload)
            with ZipFile(staged) as checked:
                if checked.testzip() or any(checked.read(n) != archive.read(n) for n in archive.namelist() if n not in changes):
                    raise ValueError('补图改变了无关工作簿部件')
            after, _ = scan_source_images(staged)
            if any(r['status'] != 'present' for r in after['products'] if r['cell'] in {t['cell'] for t in targets}):
                raise ValueError('补图后仍有无效图片')
            staged.replace(output)
        finally:
            staged.unlink(missing_ok=True)
    return {'output': str(output), 'filled': len(targets)}


def download_image(url):
    """只访问源表实际给出的Amazon图片网址，重定向也必须是图片主机。"""
    from competitor_analysis.collect_product_images import valid_image_url
    class ImageRedirect(HTTPRedirectHandler):
        def redirect_request(self, req, fp, code, msg, headers, newurl):
            if not valid_image_url(newurl):
                raise ValueError('图片重定向到了非图片地址')
            return super().redirect_request(req, fp, code, msg, headers, newurl)
    if not valid_image_url(url):
        raise ValueError('不是Amazon商品图片网址')
    with build_opener(ImageRedirect()).open(Request(url, headers={'User-Agent': 'Mozilla/5.0'}), timeout=15) as response:
        payload = response.read(25*1024*1024+1)
    return picture_bytes(payload)[0]


async def repair_source_images(source, output, cache_dir, *, site=None, postal=None, cdp=None):
    """同ASIN图片、源网址、当前商品页依次补取，单款失败先继续其它商品。"""
    from shared.research_workflow import sha, write_json
    from shared.marketplaces import get_marketplace
    from shared.browser_runtime import assert_project_browser, get_cdp_url
    from competitor_analysis.collect_product_images import collect_main_image, validate_asset, valid_image_url
    from shared.amazon_access import goto_amazon_async, AmazonAccessRequired
    from shared.browser_tabs import track_task_page, complete_task_page, close_completed_task_page_async
    scan, assets = scan_source_images(source)
    cache_dir = Path(cache_dir)
    cache_dir.mkdir(parents=True, exist_ok=True)
    manifest_path = cache_dir/'source-images.json'
    fingerprint = sha(source)
    previous = json.loads(manifest_path.read_text(encoding='utf-8')) if manifest_path.exists() else {}
    records = previous.get('products', {}) if previous.get('source_sha256') == fingerprint else {}
    manifest = {'source_sha256': fingerprint, 'products': records, 'sheet': scan['sheet']}
    needed = {}
    for item in scan['missing']:
        needed.setdefault(item['asin'], []).append(item)
    for asin, items in needed.items():
        if any(r['status'] == 'unsupported' for r in items):
            records[asin] = {'status': 'failed', 'error': items[0].get('error')}
            continue
        cached = records.get(asin, {})
        if asin in assets:
            records[asin] = {'status': 'ok', 'origin': 'same_asin_source'}
        if asin not in assets and cached.get('status') == 'ok':
            try:
                payload = Path(cached['image_path']).read_bytes()
                if hashlib.sha256(payload).hexdigest() == cached['sha256']:
                    assets[asin] = picture_bytes(payload)[0]
            except (OSError, ValueError):
                pass
        errors = []
        if asin not in assets:
            for url in dict.fromkeys(u for item in items for u in item['urls'] if valid_image_url(u)):
                try:
                    assets[asin] = await asyncio.to_thread(download_image, url)
                    records[asin] = {'status': 'ok', 'origin': 'source_url', 'image_url': url}
                    break
                except Exception as error:
                    errors.append(str(error))
        if asin in assets:
            payload, _, ext = picture_bytes(assets[asin])
            digest = hashlib.sha256(payload).hexdigest()
            path = cache_dir/f'{asin}-{digest}.{ext}'
            path.write_bytes(payload)
            records[asin] = {**records.get(asin, {}), 'status': 'ok', 'image_path': str(path.resolve()), 'sha256': digest}
        else:
            records[asin] = {'status': 'pending', 'errors': errors}
        write_json(manifest_path, manifest)
    pending = [a for a in needed if a not in assets and records[a].get('status') != 'failed']
    if pending:
        book = load_workbook(source, read_only=True)
        try:
            market = get_marketplace(site or infer_workbook_site(book)[0])
        finally:
            book.close()
        try:
            from playwright.async_api import async_playwright
            async with async_playwright() as runtime:
                browser = await runtime.chromium.connect_over_cdp(assert_project_browser(cdp or get_cdp_url()), timeout=15000)
                context = browser.contexts[0]
                consecutive_failures = 0
                for asin in pending:
                    page = next((p for p in context.pages if re.search(r'/(?:dp|gp/product)/'+asin+r'(?:[/?]|$)', p.url)), None)
                    created = page is None
                    if created:
                        page = track_task_page(await context.new_page(), '数据源补图')
                    error = None
                    for attempt in range(2):
                        try:
                            if created or attempt:
                                await goto_amazon_async(page, f'{market.amazon_base_url}/dp/{asin}')
                            asset = await collect_main_image(page, asin, cache_dir, postal_code=postal or market.postal_code,
                                                             expected_url=f'{market.amazon_base_url}/dp/{asin}')
                            assets[asin] = validate_asset(asset, asin)
                            records[asin] = {**asset, 'origin': 'product_page'}
                            error = None
                            break
                        except Exception as failure:
                            error = failure
                            if isinstance(failure, AmazonAccessRequired):
                                break
                    if error:
                        records[asin] = {'status': 'failed', 'error': str(error), 'page_url': page.url}
                        consecutive_failures += 1
                    else:
                        consecutive_failures = 0
                        if created:
                            complete_task_page(page)
                            await close_completed_task_page_async(page)
                    write_json(manifest_path, manifest)
                    if isinstance(error, AmazonAccessRequired) or consecutive_failures >= 3:
                        break
        except Exception as error:
            manifest['browser_error'] = str(error)
    # 先保存已成功的缺图；下一次重试从本批指纹缓存继续，不重下载成功项。
    patch_source_images(source, output, {a: p for a, p in assets.items() if a in needed and records[a].get('status') != 'failed'})
    final, _ = scan_source_images(output)
    manifest.update(output=str(Path(output).resolve()), remaining=[{'asin': r['asin'], 'cell': r['cell'], 'status': r['status']} for r in final['missing']],
                    checked=len(scan['products']), filled=len(scan['missing'])-len(final['missing']))
    write_json(manifest_path, manifest)
    return manifest


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--workbook', type=Path, required=True)
    parser.add_argument('--output', type=Path, required=True)
    parser.add_argument('--cache-dir', type=Path, required=True)
    parser.add_argument('--site')
    parser.add_argument('--postal-code')
    parser.add_argument('--cdp')
    args = parser.parse_args()
    result = asyncio.run(repair_source_images(args.workbook, args.output, args.cache_dir, site=args.site, postal=args.postal_code, cdp=args.cdp))
    print(json.dumps(result, ensure_ascii=False, indent=2))
    return 2 if result['remaining'] else 0


if __name__ == '__main__':
    raise SystemExit(main())
