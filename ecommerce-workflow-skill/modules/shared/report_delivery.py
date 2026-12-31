"""按本批关键词命名并交付单个工作簿，保持原文件字节不变。"""
from datetime import datetime
from itertools import count
from pathlib import Path
import hashlib
import json
import re
import shutil

from openpyxl import load_workbook
from shared.excel_inspect import is_product_source, SCREENED_SHEET
from keyword_backfill.seller_sprite_keyword_tool import find_header_index, normalize_text, parse_number


def digest(path):
    with Path(path).open('rb') as handle:
        return hashlib.file_digest(handle, 'sha256').hexdigest()


def keyword_choice(sheet):
    """优先比较相关产品数，同数再比较月搜索量，仍相同取导出顺序靠前的词。"""
    rows = sheet.iter_rows(values_only=True)
    for index, row in enumerate(rows, 1):
        headers = [normalize_text(cell) for cell in row]
        related = find_header_index(headers, ('相关产品数', '相关产品'))
        if '关键词' in headers and related is not None:
            break
        if index >= 30:
            return None
    else:
        return None
    word = headers.index('关键词')
    translation = find_header_index(headers, ('关键词翻译', '翻译'))
    volume = find_header_index(headers, ('月搜索量',))
    best = None
    for number, row in enumerate(rows, index + 1):
        term = normalize_text(row[word])
        products = parse_number(row[related])
        searches = parse_number(row[volume]) if volume is not None else 0
        if not term or products <= 0:
            continue
        if best and (products, searches) <= (best['related_products'], best['monthly_searches']):
            continue
        best = dict(keyword=term, related_products=products, monthly_searches=searches, row=number,
                    translation=normalize_text(row[translation]) if translation is not None else '')
    return best


def report_name(path, site, finished_at, keyword_zh=None):
    book = load_workbook(path, read_only=True, data_only=True)
    try:
        sheet = next((s for s in book if s.title.strip() == '关键词导出'), None)
        choice = keyword_choice(sheet) if sheet is not None else None
        if choice:
            name = keyword_zh or choice['translation']
            if not name and site != 'JP' and re.search(r'[\u3400-\u9fff]', choice['keyword']):
                name = choice['keyword']
            if not re.search(r'[\u3400-\u9fff]', name):
                # 部分导出缺中文，优先复用本批市场页中同一关键词的人工译名。
                name = ''
                market = next((s for s in book if s.title.strip().endswith('市场调研')), None)
                if market is not None:
                    for (label,) in market.iter_rows(min_col=1, max_col=1, values_only=True):
                        term, _, translated = normalize_text(label).partition('\n')
                        if term.strip().casefold() == choice['keyword'].casefold():
                            name = translated.strip(' ()（）\r\n')
                            break
                if not re.search(r'[\u3400-\u9fff]', name):
                    raise ValueError(f"最高相关产品数关键词 {choice['keyword']} 缺中文译名，请用 run --keyword-zh 交回该词中文")
        else:
            # 单项任务可能不含关键词导出，不为命名启动网页反查。
            name = next((s.title.strip()[:-3].rstrip('-_ ') for s in book
                         if is_product_source(s.title)), '')
            name = keyword_zh or name or '产品调研'
        name = re.sub(r'[<>:"/\\|?*\x00-\x1f]+', '-', name).strip(' .-')[:80].strip(' .-')
        if not name:
            raise ValueError('产品中文名为空，请核对本批关键词译名')
        date = datetime.fromisoformat(finished_at).astimezone().strftime('%y%m%d')
        return f'{name}-{site}-{date}', choice
    finally:
        book.close()


def screened_source(directory, source, site):
    """仅绑定同批准备阶段已校验的清洗副本，手动输入且未筛选时不附加文件。"""
    checkpoint = directory / 'selection.json'
    if not checkpoint.exists():
        if (directory / 'screening-result.json').exists() or (directory / 'AI自动筛选数据源.xlsx').exists():
            raise ValueError('缺少本批选款记录，无法核实筛选副本')
        return None
    selection = json.loads(checkpoint.read_text(encoding='utf-8-sig'))
    path = directory / 'AI自动筛选数据源.xlsx'
    if not any(selection.get(k) for k in ('screening', 'cleaned_source', 'cleaned_source_hash', 'screening_hash')):
        if path.exists() or (directory / 'screening-result.json').exists():
            raise ValueError('筛选副本与本批选款记录不一致，不能漏交或混用')
        return None
    if (selection.get('site') != site or Path(selection.get('workbook') or '').resolve() != Path(source).resolve()
            or Path(selection.get('cleaned_source') or '').resolve() != path.resolve()
            or not path.is_file() or digest(path) != selection.get('cleaned_source_hash')):
        raise ValueError('本批筛选副本缺失、已变化或与报告不匹配，不能交付')
    return {'path': str(path), 'sha256': selection['cleaned_source_hash']}


def bound_screening(state, directory):
    """旧批次回查选款记录，新批次复核准备阶段绑定的筛选指纹。"""
    screened = state.get('screened_source')
    if 'screened_source' not in state:
        screened = screened_source(directory, state['source'], state['context']['site'])
    if screened:
        path = Path(screened['path'])
        if not path.is_file() or digest(path) != screened['sha256']:
            raise ValueError('本批筛选副本缺失或已变化，不能交付')
    return screened


def publish(state, directory, destination):
    """只交付验收后的报告，独占创建，已有相同成品时直接复用。"""
    report = Path(state['current_workbook'])
    final = state['stages']['final']
    report_hash = final.get('files', {}).get(str(report))
    if final['status'] != 'succeeded' or digest(report) != report_hash:
        raise ValueError('最终报告未通过验收或文件发生变化')
    screened = bound_screening(state, directory)
    if screened:
        from shared.screened_sheet import screening_rows
        if screening_rows(report, delivered=True)[1:] != screening_rows(screened['path'])[1:]:
            raise ValueError('报告中筛选页的商品或清洗记录与本批不符')
    stem, choice = report_name(report, state['context']['site'], final['finished_at'], state.get('keyword_zh'))
    destination.mkdir(parents=True, exist_ok=True)
    for number in count(1):
        base = stem if number == 1 else f'{stem}-{number}'
        target = destination / f'{base}.xlsx'
        if target.exists():
            try:
                if not target.is_file() or digest(target) != report_hash:
                    continue
            except PermissionError:
                continue
        else:
            try:
                writer = target.open('xb')
            except FileExistsError:
                continue
            try:
                with writer, report.open('rb') as reader:
                    shutil.copyfileobj(reader, writer)
                if digest(target) != report_hash:
                    raise ValueError(f'交付副本校验失败，文件为 {target.name}')
            except Exception:
                target.unlink(missing_ok=True)
                raise
        return {'workbook': str(target), 'keyword': choice, 'screened_sheet': SCREENED_SHEET if screened else None,
                'hashes': {'workbook': report_hash}, 'stem': base}
