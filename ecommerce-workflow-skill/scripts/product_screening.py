"""绑定本批相关性判断，保存保留名单和不覆盖原件的筛选副本。"""
from copy import copy
from pathlib import Path
import re
from tempfile import TemporaryDirectory
from xml.dom import minidom
from zipfile import ZipFile

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

from shared import cell_image_embedding as xml
from shared.excel_inspect import SCREENED_SHEET
from shared.marketplaces import get_marketplace
from shared.source_images import relations, worksheet
from shared.source_columns import normalize_source_columns


SCREENING_GUIDANCE = (
    '先读取本批主商品，按实际品类、购买目的和必要兼容条件确定相关性。'
    '批量按标题粗筛，再结合已有五点、关键特征、规格及本地图片细筛，不逐款访问网页。'
    '用途能迁移、尺寸可比的商品保留，具体边界随主商品判断，不套用固定品类规则。'
    '信息不足或图文冲突时不确定保留，仅有明确不相关证据才排除。'
    '覆盖全部有效ASIN，零销量、缺销量或缺星级也须判断相关性，不能据此排除市场样本。'
    '填写 decisions，每个ASIN包含 status（保留/不确定保留/排除）、reason 和可选 missing 列表。'
    '保留待办中的 main、site 和 source_sha256，用 run --screening 交回当前AI判断。'
)
STATUSES = {'保留', '不确定保留', '排除'}


def validate_screening(document, asins, *, main, site, source_hash):
    """拒绝漏判、串批或排除主商品，语义判断由当前AI完成。"""
    if not isinstance(document, dict):
        raise ValueError('清洗决定应为JSON对象')
    if (not document.get('site') or document.get('main') != main or document.get('source_sha256') != source_hash
            or get_marketplace(document.get('site')).code != get_marketplace(site).code):
        raise ValueError('清洗决定的主商品、站点或原表指纹与本批不一致')
    decisions = document.get('decisions')
    ordered = list(dict.fromkeys(asins))
    if not isinstance(decisions, dict) or set(decisions) != set(ordered):
        raise ValueError('清洗决定必须覆盖本批全部有效ASIN，不能漏判或混入表外商品')
    for asin, item in decisions.items():
        if (not isinstance(item, dict) or item.get('status') not in STATUSES
                or not isinstance(item.get('reason'), str) or not item['reason'].strip()):
            raise ValueError(f'{asin} 的清洗状态或判断依据无效')
        if not isinstance(item.get('missing', []), list) or any(
                not isinstance(value, str) or not value.strip() for value in item.get('missing', [])):
            raise ValueError(f'{asin} 的缺项应为字段名称列表')
    if main in decisions and decisions[main]['status'] == '排除':
        raise ValueError('主商品始终保留，请核对清洗决定')
    return {
        'main': main, 'site': get_marketplace(site).code, 'source_sha256': source_hash,
        'decisions': decisions,
        'retained_asins': [a for a in ordered if decisions[a]['status'] != '排除'],
        'excluded_asins': [a for a in ordered if decisions[a]['status'] == '排除'],
        'uncertain_asins': [a for a in ordered if decisions[a]['status'] == '不确定保留'],
    }


def write_screened_copy(source, output, screening):
    """按ZIP删除非保留商品行，保留原行号、格式、链接及存活图片，无整本重存。"""
    source, output = Path(source), Path(output)
    if source.resolve() == output.resolve() or output.exists():
        raise ValueError('筛选副本必须使用新的文件路径，不能覆盖原件')
    book = load_workbook(source, read_only=True, data_only=True)
    try:
        choices = [s for s in book if s.title.strip() != SCREENED_SHEET and not any(w in s.title for w in ('评价', '评论'))
                   and sum(str(c.value or '').strip() == 'ASIN' for c in s[1]) == 1]
        if len(choices) != 1:
            raise ValueError('筛选副本需要唯一含ASIN列的商品页')
        sheet = choices[0]
        headers = [str(c.value or '').strip() for c in sheet[1]]
        column = headers.index('ASIN')
        kept_rows, seen = {}, set()
        for number, values in enumerate(sheet.values, 1):
            if number == 1:
                continue
            asin = str(values[column] or '').strip().upper() if column < len(values) else ''
            if asin in screening['retained_asins'] and asin not in seen:
                kept_rows[number] = asin
                seen.add(asin)
        title = sheet.title
    finally:
        book.close()
    output.parent.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(dir=output.parent) as folder, ZipFile(source) as archive:
        part = worksheet(archive, title)
        doc = minidom.parseString(archive.read(part))
        removed = set()
        for row in list(xml._all(doc, xml.MAIN, 'row')):
            number = int(row.getAttribute('r'))
            if number != 1 and number not in kept_rows:
                removed.add(number)
                row.parentNode.removeChild(row)
                continue
            item = screening['decisions'].get(kept_rows.get(number), {})
            values = ('AI筛选状态', 'AI筛选依据', 'AI资料缺项') if number == 1 else (
                item['status'], item['reason'], '、'.join(item.get('missing', [])))
            for offset, value in enumerate(values, len(headers) + 1):
                cell = xml._add(row, xml.MAIN, 'c', {'r': f'{get_column_letter(offset)}{number}', 't': 'inlineStr'})
                inline = xml._add(cell, xml.MAIN, 'is')
                xml._add(inline, xml.MAIN, 't', text=value)
            if row.hasAttribute('spans'):
                row.removeAttribute('spans')
        # 不移动存活行，原公式、超链接和WPS DISPIMG地址仍指向同一商品。
        for link in list(xml._all(doc, xml.MAIN, 'hyperlink')):
            match = re.fullmatch(r'\$?[A-Z]+\$?(\d+)', link.getAttribute('ref'))
            if match and int(match[1]) in removed:
                link.parentNode.removeChild(link)
        last = max([1, *kept_rows])
        for node in xml._all(doc, xml.MAIN, 'dimension'):
            node.setAttribute('ref', f'A1:{get_column_letter(len(headers) + 3)}{last}')
        patches = {part: doc.toxml(encoding='utf-8')}
        for relation in relations(archive, part).values():
            kind = relation.getAttribute('Type').rsplit('/', 1)[-1]
            if kind not in ('drawing', 'comments', 'vmlDrawing'):
                continue
            target = xml._resolve(part, relation.getAttribute('Target'))
            related = minidom.parseString(archive.read(target))
            if kind == 'drawing':
                for anchor in list(related.documentElement.childNodes):
                    starts = xml._all(anchor, xml.XDR, 'from') if anchor.nodeType == anchor.ELEMENT_NODE else []
                    rows = xml._all(starts[0], xml.XDR, 'row') if starts else []
                    if rows and int(xml._text(rows[0])) + 1 in removed:
                        anchor.parentNode.removeChild(anchor)
            elif kind == 'comments':
                for note in list(xml._all(related, xml.MAIN, 'comment')):
                    if int(re.search(r'\d+', note.getAttribute('ref'))[0]) in removed:
                        note.parentNode.removeChild(note)
            else:
                for shape in list(related.getElementsByTagNameNS('urn:schemas-microsoft-com:vml', 'shape')):
                    rows = shape.getElementsByTagNameNS('urn:schemas-microsoft-com:office:excel', 'Row')
                    if rows and int(xml._text(rows[0])) + 1 in removed:
                        shape.parentNode.removeChild(shape)
            patches[target] = related.toxml(encoding='utf-8')
        staged = Path(folder) / 'screened.xlsx'
        with ZipFile(staged, 'w') as result:
            for info in archive.infolist():
                result.writestr(copy(info), patches.get(info.filename, archive.read(info)))
        ordered = normalize_source_columns(staged, Path(folder) / 'ordered.xlsx', sheet_name=title)
        Path(ordered['workbook']).replace(output)
    return output
