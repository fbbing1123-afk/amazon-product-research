"""在最终嵌图前追加本批筛选页，保留报告已有工作表和媒体的原始字节。"""
from pathlib import Path
import posixpath
from tempfile import TemporaryDirectory
from xml.dom import minidom
from zipfile import ZipFile, ZIP_DEFLATED

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

from shared.cell_image_embedding import (
    MAIN, REL, OFFICE, CONTENT, CELL_PART, _add, _all, _children, _rels, _resolve, _text,
)
from shared.excel_inspect import SCREENED_SHEET
from shared.source_images import worksheet

BOOK = 'xl/workbook.xml'
TYPES = '[Content_Types].xml'
STYLES = 'xl/styles.xml'
FIELDS = ('AI筛选状态', 'AI筛选依据', 'AI资料缺项')


def screening_rows(path, *, delivered=False):
    """按表头定位，核对商品行号及清洗决定，不将说明页或补齐后的源表当成筛选表。"""
    book = load_workbook(path, read_only=True)
    try:
        matches = []
        for sheet in book:
            if delivered and sheet.title != SCREENED_SHEET:
                continue
            header = [str(c or '').strip() for c in next(sheet.iter_rows(max_row=1, values_only=True), ())]
            if all(header.count(k) == 1 for k in ('ASIN', *FIELDS)):
                matches.append((sheet, header))
        if len(matches) != 1 or (delivered and matches[0][0].sheet_state != 'visible'):
            raise ValueError('缺少唯一可见的AI自动筛选数据源或筛选字段')
        sheet, header = matches[0]
        columns = [header.index(k) for k in ('ASIN', *FIELDS)]
        records = []
        for number, row in enumerate(sheet.iter_rows(min_row=2, values_only=True), 2):
            values = tuple(row[i] or '' for i in columns)
            if any(values):
                records.append((number, *values))
        return sheet.title, header, records
    finally:
        book.close()


def _xml(doc):
    return doc.toxml(encoding='utf-8')


def _merge_styles(src, dst, sheet):
    """原样式索引不动，筛选页引用的字体、边框、填充、数字格式和单元格样式另行映射。"""
    groups = ['numFmts', 'fonts', 'fills', 'borders', 'cellStyleXfs', 'cellXfs', 'cellStyles',
              'dxfs', 'tableStyles', 'colors', 'extLst']
    offsets, formats = {}, {}
    root = dst.documentElement
    for group, kind in [('numFmts', 'numFmt'), ('fonts', 'font'), ('fills', 'fill'), ('borders', 'border'),
                        ('cellStyleXfs', 'xf'), ('cellXfs', 'xf'), ('dxfs', 'dxf')]:
        sources = _children(src.documentElement, MAIN, group)
        if not sources or not (items := _children(sources[0], MAIN, kind)):
            continue
        existing = _children(root, MAIN, group)
        if existing:
            target = existing[0]
        else:
            later = next((n for n in root.childNodes if n.localName in groups[groups.index(group)+1:]), None)
            target = _add(root, MAIN, group)
            if later:
                root.insertBefore(target, later)
        previous = _children(target, MAIN, kind)
        offsets[group] = len(previous)
        if group == 'numFmts':
            start = max([163, *(int(n.getAttribute('numFmtId')) for n in previous)]) + 1
            formats = {n.getAttribute('numFmtId'): str(start+i) for i, n in enumerate(items)}
        for item in items:
            node = dst.importNode(item, True)
            for key, owner in [('fontId', 'fonts'), ('fillId', 'fills'), ('borderId', 'borders'),
                               ('xfId', 'cellStyleXfs')]:
                if node.hasAttribute(key):
                    node.setAttribute(key, str(int(node.getAttribute(key)) + offsets[owner]))
            if node.getAttribute('numFmtId') in formats:
                node.setAttribute('numFmtId', formats[node.getAttribute('numFmtId')])
            target.appendChild(node)
        target.setAttribute('count', str(len(previous)+len(items)))
    for tag, attr, group in [('row', 's', 'cellXfs'), ('col', 'style', 'cellXfs'),
                             ('c', 's', 'cellXfs'), ('cfRule', 'dxfId', 'dxfs')]:
        for node in _all(sheet, MAIN, tag):
            if node.hasAttribute(attr) or tag == 'c':
                node.setAttribute(attr, str(int(node.getAttribute(attr) or 0) + offsets[group]))


def _prepare_cells(source, sheet, headers, styles):
    # 将共享字符串转为内联富文本，避免两个工作簿的字符串编号互相覆盖。
    strings = (_all(minidom.parseString(source.read('xl/sharedStrings.xml')), MAIN, 'si')
               if 'xl/sharedStrings.xml' in source.namelist() else [])
    for cell in _all(sheet, MAIN, 'c'):
        if cell.getAttribute('t') == 's':
            value = _children(cell, MAIN, 'v')[0]
            item = strings[int(_text(value))]
            cell.removeChild(value)
            cell.setAttribute('t', 'inlineStr')
            inline = _add(cell, MAIN, 'is')
            for child in item.childNodes:
                inline.appendChild(sheet.importNode(child, True))
    for view in _all(sheet, MAIN, 'sheetView'):
        view.setAttribute('tabSelected', '0')
    # 仅给新增且未设置宽度的判断列设置阅读宽度，沿用原表的表头样式。
    columns = _all(sheet, MAIN, 'cols')
    if not columns:
        columns = [_add(sheet.documentElement, MAIN, 'cols')]
        sheet.documentElement.insertBefore(columns[0], _all(sheet, MAIN, 'sheetData')[0])
    first = _all(sheet, MAIN, 'row')[0]
    cells = {c.getAttribute('r'): c for c in _children(first, MAIN, 'c')}
    style = cells[get_column_letter(headers.index('ASIN')+1)+'1'].getAttribute('s')
    fields = set()
    for key, width in zip(FIELDS, (20, 96, 42)):
        col = headers.index(key)+1
        fields.add(get_column_letter(col))
        if not any(int(c.getAttribute('min')) <= col <= int(c.getAttribute('max'))
                   for c in _children(columns[0], MAIN, 'col')):
            _add(columns[0], MAIN, 'col', {'min': col, 'max': col, 'width': width, 'customWidth': 1})
        cell = cells[get_column_letter(col)+'1']
        if style and not cell.hasAttribute('s'):
            cell.setAttribute('s', style)
    # 新增的说明列原本没有样式，长判断依据需要在原商品行高内换行。
    formats = _all(styles, MAIN, 'cellXfs')[0]
    wrapped = _children(formats, MAIN, 'xf')[0].cloneNode(True)
    index = len(_children(formats, MAIN, 'xf'))
    wrapped.setAttribute('applyAlignment', '1')
    alignment = _children(wrapped, MAIN, 'alignment')
    align = alignment[0] if alignment else _add(wrapped, MAIN, 'alignment')
    align.setAttribute('vertical', 'center')
    align.setAttribute('wrapText', '1')
    formats.appendChild(wrapped)
    formats.setAttribute('count', str(index+1))
    for cell in _all(sheet, MAIN, 'c'):
        address = cell.getAttribute('r')
        if address not in cells and address.rstrip('0123456789') in fields and not cell.hasAttribute('s'):
            cell.setAttribute('s', str(index))


def _copy_parts(source, old, new, types, changes, occupied):
    """仅迁移筛选页的关系树，外链保持原地址，图片和绘图等内部部件使用独立路径。"""
    src = minidom.parseString(source.read(TYPES))
    overrides = {n.getAttribute('PartName'): n.getAttribute('ContentType') for n in _all(src, CONTENT, 'Override')}
    defaults = {n.getAttribute('Extension'): n.getAttribute('ContentType') for n in _all(src, CONTENT, 'Default')}
    mapped = {old: new}
    pending = [old]
    for part in pending:
        name = mapped[part]
        content = overrides.get('/'+part) or defaults.get(part.rsplit('.', 1)[-1])
        if not content:
            raise ValueError(f'筛选页缺少部件类型 {part}')
        _add(types.documentElement, CONTENT, 'Override', {'PartName': '/'+name, 'ContentType': content})
        if _rels(part) not in source.namelist():
            continue
        doc = minidom.parseString(source.read(_rels(part)))
        for link in _all(doc, REL, 'Relationship'):
            if link.getAttribute('TargetMode') == 'External':
                continue
            target = _resolve(part, link.getAttribute('Target'))
            if target not in mapped:
                folder, base = posixpath.split(target)
                dest = f'{folder}/screened-{base}'
                while dest in occupied or dest in changes:
                    dest = posixpath.join(folder, 'new-'+posixpath.basename(dest))
                mapped[target] = dest
                changes[dest] = source.read(target)
                pending.append(target)
            link.setAttribute('Target', posixpath.relpath(mapped[target], posixpath.dirname(name)))
        changes[_rels(name)] = _xml(doc)


def append_screened_sheet(report, screened, output):
    """只在浮动检查点合页，后续沿用统一嵌图和显示检查。"""
    title, headers, _ = screening_rows(screened)
    with TemporaryDirectory(dir=Path(output).parent) as folder, ZipFile(report) as archive:
        with ZipFile(screened) as original:
            embedded = CELL_PART in original.namelist() and b'DISPIMG' in original.read(worksheet(original, title))
        if embedded:
            from shared.image_conversion import convert_wps_dispimg_to_floating
            temp = Path(folder) / 'floating.xlsx'
            if convert_wps_dispimg_to_floating(Path(screened), temp, title)['missing']:
                raise ValueError('筛选页存在无法读取的单元格图片')
            screened = temp
        book, rels, types, styles = [minidom.parseString(archive.read(p)) for p in (BOOK, _rels(BOOK), TYPES, STYLES)]
        sheets = _all(book, MAIN, 'sheet')
        if any(s.getAttribute('name').strip() == SCREENED_SHEET for s in sheets):
            raise ValueError('已有同名筛选页，请从本批合页前的检查点恢复，避免混用或覆盖')
        number = max(int(s.getAttribute('sheetId')) for s in sheets)+1
        occupied = set(archive.namelist())
        ids = {r.getAttribute('Id') for r in _all(rels, REL, 'Relationship')}
        while f'xl/worksheets/sheet{number}.xml' in occupied or f'rId{number}' in ids:
            number += 1
        new = f'xl/worksheets/sheet{number}.xml'
        rid = f'rId{number}'
        _add(sheets[0].parentNode, MAIN, 'sheet',
             {'name': SCREENED_SHEET, 'sheetId': number, 'xmlns:r': OFFICE, 'r:id': rid})
        _add(rels.documentElement, REL, 'Relationship',
             {'Id': rid, 'Type': OFFICE+'/worksheet', 'Target': new[3:]})
        changes = {BOOK: _xml(book), _rels(BOOK): _xml(rels)}
        with ZipFile(screened) as source:
            old = worksheet(source, title)
            sheet = minidom.parseString(source.read(old))
            source_styles = minidom.parseString(source.read(STYLES))
            _prepare_cells(source, sheet, headers, source_styles)
            _merge_styles(source_styles, styles, sheet)
            changes[new] = _xml(sheet)
            _copy_parts(source, old, new, types, changes, occupied)
        changes.update({TYPES: _xml(types), STYLES: _xml(styles)})
        with ZipFile(output, 'x', compression=ZIP_DEFLATED) as result:
            for entry in archive.infolist():
                if entry.filename not in changes:
                    result.writestr(entry, archive.read(entry))
            for name, payload in changes.items():
                result.writestr(name, payload)
    return output
