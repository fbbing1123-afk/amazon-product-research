"""成品只读快检。核对嵌图前后结构，并只渲染本批需要查看的报告页。"""
from __future__ import annotations

import hashlib
import json
import os
from pathlib import Path
import posixpath
import shutil
import subprocess
import uuid
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from openpyxl.utils import coordinate_to_tuple, get_column_letter, range_boundaries
from PIL import Image, ImageChops

from shared.cell_image_embedding import MAIN, OFFICE, XDR, ART, DISPIMG_PATTERN, CELL_PART, CELL_RELS
from shared.report_delivery import digest


ROOT = Path(__file__).resolve().parents[2]
PREFIX = 'display.'
SHEETS = {'market': '市场调研', 'competitor': '竞品分析'}
SCOPES = {'full': ('market', 'competitor'), 'market': ('market',), 'keywords': ('market',),
          'competitor': ('competitor',), 'reviews': ('competitor',)}
CHECKS = ['中文和富文本是否截断', '图片与图表是否缺失、重叠或遮挡',
          '边框及合并区域是否错位', '文字、数字与链接是否溢出']


def _relations(archive, part, rels):
    return {r.get('Id'): posixpath.normpath(posixpath.join(posixpath.dirname(part), r.get('Target'))).lstrip('/')
            for r in ET.fromstring(archive.read(rels)) if r.get('TargetMode') != 'External'}


def _media(archive):
    if CELL_PART not in archive.namelist():
        return {}
    targets = _relations(archive, CELL_PART, CELL_RELS)
    found = {}
    for item in ET.fromstring(archive.read(CELL_PART)):
        props = item.find(f'.//{{{XDR}}}cNvPr')
        blip = item.find(f'.//{{{ART}}}blip')
        if props is None or blip is None:
            continue
        name = props.get('name')
        if name in found:
            raise ValueError(f'单元格图片编号重复 {name}')
        found[name] = targets.get(blip.get(f'{{{OFFICE}}}embed'))
    return found


def _sheet_signature(root, compare=True):
    # 以样式表原字节、每格样式编号和行列属性核对字体、边框及布局。
    layout = [(e.tag, e.attrib) for e in root.iter() if e.tag.rsplit('}', 1)[-1] in
              ('sheetFormatPr', 'col', 'mergeCell', 'hyperlink', 'row') and
              not (e.tag == f'{{{MAIN}}}row' and len(e.attrib) == 1)]
    styles, values, pictures = {}, {}, {}
    for cell in root.iter(f'{{{MAIN}}}c'):
        ref = cell.get('r')
        if cell.get('s'):
            styles[ref] = cell.get('s')
        formula = cell.findtext(f'{{{MAIN}}}f') or ''
        match = DISPIMG_PATTERN.search(formula)
        if match:
            if ref in pictures:
                raise ValueError(f'单元格图片位置重复 {ref}')
            pictures[ref] = match[1]
        elif len(cell) and (formula or ''.join(cell.itertext()) or cell.find(f'{{{MAIN}}}f') is not None):
            values[ref] = ET.tostring(cell, encoding='utf-8') if compare else True
    return layout, styles, values, pictures


def inspect_report(report, before, scope, embedding):
    """基于嵌图前检查点和转换清单核对每张工作表，数据源从不加入预览。"""
    parts, stats, seen = [], {}, {}
    entries = embedding['images']
    expected = {(item['sheet'], item['cell']): item for item in entries}
    if len(expected) != len(entries) or len(entries) != embedding['embedded']:
        raise ValueError('嵌图清单数量或锚点重复')
    with ZipFile(before) as old, ZipFile(report) as new:
        if new.testzip():
            raise ValueError('成品压缩包损坏')
        names = set(new.namelist())
        media = _media(new)
        replacements = {e['media'] for e in entries}
        for name in old.namelist():
            if name in ('xl/styles.xml', 'xl/sharedStrings.xml', 'xl/workbook.xml') or name.startswith('xl/worksheets/_rels/'):
                if name not in names or old.read(name) != new.read(name):
                    raise ValueError(f'样式、工作表或链接关系发生变化 {name}')
            if name.startswith('xl/media/') and name not in replacements:
                if name not in names or old.read(name) != new.read(name):
                    raise ValueError(f'原媒体发生变化 {name}')
        sheets = _relations(new, 'xl/workbook.xml', 'xl/_rels/workbook.xml.rels')
        for sheet in ET.fromstring(new.read('xl/workbook.xml')).iter(f'{{{MAIN}}}sheet'):
            title = sheet.get('name')
            part = sheets[sheet.get(f'{{{OFFICE}}}id')]
            raw = new.read(part)
            root = ET.fromstring(raw)
            previous = old.read(part)
            layout, styles, values, pictures = _sheet_signature(root, raw != previous)
            if raw != previous:
                a, b, c, prior = _sheet_signature(ET.fromstring(previous))
                if (layout, styles, values) != (a, b, c) or any(pictures.get(k) != v for k, v in prior.items()):
                    raise ValueError(f'{title} 嵌图前后布局、样式、文字或原图片位置不一致')
                if set(pictures) - set(prior) != {ref for t, ref in expected if t == title} - set(prior):
                    raise ValueError(f'{title} 新增单元格图片与清单不符')
            for ref, image_id in pictures.items():
                target = media.get(image_id)
                if not target or target not in names:
                    raise ValueError(f'{title}!{ref} 缺少图片资源')
                if target not in seen:
                    payload = new.read(target)
                    if not payload:
                        raise ValueError(f'{title}!{ref} 图片为空')
                    seen[target] = hashlib.sha256(payload).hexdigest()
                item = expected.pop((title, ref), None)
                if item and (item['image_id'], item['media'], item['sha256']) != (image_id, target, seen[target]):
                    raise ValueError(f'{title}!{ref} 原图或落点不一致')
            if root.find(f'{{{MAIN}}}drawing') is not None:
                folder, file = posixpath.split(part)
                rels = _relations(new, part, f'{folder}/_rels/{file}.rels')
                for node in root.findall(f'{{{MAIN}}}drawing'):
                    drawing = ET.fromstring(new.read(rels[node.get(f'{{{OFFICE}}}id')]))
                    if drawing.find(f'.//{{{XDR}}}pic') is not None:
                        raise ValueError(f'{title} 仍有浮动图片')
            stats[title] = {'images': len(pictures), 'styled_cells': len(styles)}
            for key in SCOPES[scope]:
                if not title.strip().endswith(SHEETS[key]):
                    continue
                coords = [coordinate_to_tuple(ref) for ref in (*values, *pictures)]
                if not coords:
                    raise ValueError(f'{title} 预览区域为空')
                bottom, right = map(max, zip(*coords))
                for merge in root.iter(f'{{{MAIN}}}mergeCell'):
                    x, y, end_x, end_y = range_boundaries(merge.get('ref'))
                    if f'{get_column_letter(x)}{y}' in values or f'{get_column_letter(x)}{y}' in pictures:
                        bottom, right = max(bottom, end_y), max(right, end_x)
                parts.append(dict(sheet=title, id=key, area=f'A1:{get_column_letter(right)}{bottom}',
                                  orientation=1, width=3000 if key == 'market' else 3100))
        if expected or sorted(p['id'] for p in parts) != sorted(SCOPES[scope]):
            raise ValueError('缺少清单中的图片或待检查工作表不唯一')
    return {'parts': parts, 'sheets': stats}


def render(report, folder, plan):
    """独立 PowerShell 进程只操作只读副本，关闭本实例后再转换 PDF。"""
    if os.name != 'nt':
        raise ValueError('后台渲染需要 Windows 和 WPS 表格')
    job = folder / 'plan.json'
    job.write_text(json.dumps(plan, ensure_ascii=False), encoding='utf-8')
    copy = folder / 'preview-copy.xlsx'
    shutil.copyfile(report, copy)
    try:
        if digest(copy) != plan['sha256']:
            raise ValueError('待渲染副本和成品内容不一致')
        cmd = ['powershell.exe', '-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass',
               '-File', str(ROOT/'scripts/render_wps_preview.ps1'), '-Plan', str(job)]
        proc = subprocess.run(cmd, capture_output=True, encoding='utf-8', errors='replace',
                              creationflags=subprocess.CREATE_NO_WINDOW, timeout=75)
        (folder/'render.log').write_text(proc.stdout + proc.stderr, encoding='utf-8')
        if proc.returncode:
            raise ValueError(f'WPS 后台渲染未完成，详见 {folder / "render.log"}')
    finally:
        copy.unlink(missing_ok=True)


def crop_preview(path):
    """只裁掉页边空白，过小或空白的预览必须重新渲染。"""
    with Image.open(path) as raw:
        im = raw.convert('RGB')
    bounds = ImageChops.difference(im, Image.new('RGB', im.size, 'white')).getbbox()
    if not bounds or bounds[2] - bounds[0] < 550 or bounds[3] - bounds[1] < 150:
        raise ValueError(f'预览空白或缩放异常 {path.name}')
    im = im.crop((bounds[0]-2, bounds[1]-2, bounds[2]+2, bounds[3]+2))
    im.save(path, compress_level=2)
    return list(im.size)


def prepare_check(report, before, scope, embedding, directory, timer):
    folder = directory / 'display' / uuid.uuid4().hex
    folder.mkdir(parents=True)
    with timer.measure(PREFIX+'structure', 'delivery', '成品结构及图片检查'):
        signature = digest(report)
        plan = inspect_report(report, before, scope, embedding)
        plan.update(sha256=signature, scope=scope, check_id=folder.name, workbook=str(report))
    with timer.measure(PREFIX+'render', 'delivery', 'WPS 后台只读渲染'):
        render(report, folder, plan)
        for part in plan['parts']:
            preview = folder / (part['id'] + '.png')
            part.update(path=str(preview), pixels=crop_preview(preview), sha256=digest(preview))
        if signature != digest(report):
            raise ValueError('渲染期间原文件发生变化')
    plan.update(status='waiting_ai', checks=CHECKS)
    (folder/'manifest.json').write_text(json.dumps(plan, ensure_ascii=False, indent=2), encoding='utf-8')
    timer.begin(PREFIX+'review', 'delivery', 'AI 预览图检查', status='waiting_ai')
    return plan


def review_task(plan):
    return {'stage': 'display_check', 'status': plan['status'], 'workbook': plan['workbook'],
            'check_id': plan['check_id'], 'sha256': plan['sha256'], 'parts': plan['parts'], 'checks': CHECKS,
            'documentation': str(ROOT/'docs/fast_display_check.md'),
            'completion': '当前AI一次查看全部本批PNG并逐页记录观察。异常时定位区域、定点修复和重验。禁止跳过看图直接填写通过。'
                          '用 run --display-review 交回 JSON。无需用户手动检查，不使用 Computer Use。',
            'result_fields': {'check_id': '本次检查编号', 'sha256': '本批工作簿指纹',
                              'pages': {'每个预览id': {'status': 'pass 或 fail', 'note': '具体区域和观察结果'}}}}


def confirm_review(plan, review, timer):
    """逐页核对本次检查编号和证据，不把预览生成成功当作看图通过。"""
    if (not isinstance(review, dict) or review.get('check_id') != plan['check_id']
            or review.get('sha256') != plan['sha256'] or digest(plan['workbook']) != plan['sha256']):
        raise ValueError('显示检查编号或成品指纹不符')
    pages = review.get('pages')
    if not isinstance(pages, dict) or set(pages) != {p['id'] for p in plan['parts']}:
        raise ValueError('必须逐页提交所有本批预览的检查结果')
    issues = []
    for part in plan['parts']:
        if digest(part['path']) != part['sha256']:
            raise ValueError('预览图发生变化，请重新渲染')
        page = pages[part['id']]
        if (not isinstance(page, dict) or page.get('status') not in ('pass', 'fail')
                or not isinstance(page.get('note'), str) or len(page['note'].strip()) < 6):
            raise ValueError('每页必须明确通过或失败并说明实际观察')
        if page['status'] == 'fail':
            issues.append(part['sheet']+' '+page['note'])
    plan.update(status='failed' if issues else 'succeeded', review=review, issues=issues)
    timer.finish(PREFIX+'review', status=plan['status'])
    path = Path(plan['parts'][0]['path']).parent / 'review.json'
    path.write_text(json.dumps(review, ensure_ascii=False, indent=2), encoding='utf-8')
    return not issues
