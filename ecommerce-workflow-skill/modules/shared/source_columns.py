"""按表头移动商品源整列，用ZIP定点写入保留原生图片和单元格格式。"""
from __future__ import annotations

from copy import copy
from pathlib import Path
import re
import tempfile
from xml.dom import minidom
from zipfile import ZipFile

from openpyxl import load_workbook
from openpyxl.formula import Tokenizer
from openpyxl.formula.translate import Translator
from openpyxl.utils.cell import column_index_from_string, get_column_letter, range_boundaries

from shared import cell_image_embedding as xml
from shared.source_images import relations, worksheet


PRIORITY_HEADERS = ('月销量', '月销售额', '价格', '上架时间')
ADDRESS = re.compile(r'(?P<a>\$?)(?P<c>[A-Z]{1,3})(?P<r>\$?[1-9][0-9]*)?$', re.I)


def column_order(headers):
    """只识别四个目标字段，保留币种表头及其它列的相对次序。"""
    from shared.marketplaces import MARKETPLACES
    currencies = {m.currency_symbol for m in MARKETPLACES.values()} | {m.currency_code for m in MARKETPLACES.values()} | {'￥'}
    labels = []
    for value in headers:
        label = re.sub(r'\s+', '', str(value or '')).replace('（', '(').replace('）', ')')
        for currency in currencies:
            if label.casefold().endswith(f'({currency})'.casefold()):
                label = label[:-(len(currency) + 2)]
                break
        labels.append(label)
    asins = [i for i, label in enumerate(labels, 1) if label.upper() == 'ASIN']
    if len(asins) != 1:
        raise ValueError('调整商品源列需要唯一的ASIN表头')
    priority = []
    for field in PRIORITY_HEADERS:
        matches = [i for i, label in enumerate(labels, 1) if label == field]
        if len(matches) > 1:
            raise ValueError(f'商品源有多个{field}列，不能混淆不同金额或数据')
        priority.extend(matches)
    remaining = [i for i in range(1, len(labels) + 1) if i not in priority]
    position = remaining.index(asins[0]) + 1
    return remaining[:position] + priority + remaining[position:]


def _range_parts(value, mapping):
    """范围按实际覆盖的列重排，非连续范围拆开以免引用到其它字段。"""
    ends = value.split(':')
    matches = [ADDRESS.fullmatch(end) for end in ends]
    if len(ends) > 2 or not all(matches):
        return [value]
    first, last = matches[0], matches[-1]
    start, end = (column_index_from_string(m['c']) for m in (first, last))
    if end < start:
        return [value]
    columns = sorted(mapping.get(c, c) for c in range(start, end + 1))
    groups = []
    for col in columns:
        if groups and col == groups[-1][-1] + 1:
            groups[-1].append(col)
        else:
            groups.append([col])
    def address(match, col):
        return match['a'] + get_column_letter(col) + (match['r'] or '')
    result = []
    for group in groups:
        left, right = address(first, group[0]), address(last, group[-1])
        result.append(left if left == right and first['r'] else left + ':' + right)
    return result


def _reference(value, mapping, *, single=False):
    parts = [p for area in value.split() for p in _range_parts(area, mapping)]
    if single and len(parts) != 1:
        raise ValueError(f'移动列会拆开原有合并区域或表格范围 {value}，原件保持不变')
    return ' '.join(parts)


def _formula(expression, owner, title, mapping):
    if not expression:
        return expression
    tokens = Tokenizer('=' + expression)
    for token in tokens.items:
        if token.type != 'OPERAND' or token.subtype != 'RANGE':
            continue
        prefix, mark, reference = token.value.rpartition('!')
        selected = (prefix[1:-1].replace("''", "'") if prefix.startswith("'") and prefix.endswith("'") else prefix) if mark else owner
        if selected is None or selected.casefold() != title.casefold():
            continue
        # 外部工作簿及结构化表引用不属于本次商品源地址。
        if '[' in token.value or not all(ADDRESS.fullmatch(p) for p in reference.split(':')):
            continue
        if ':' not in reference and not ADDRESS.fullmatch(reference)['r']:
            continue
        ranges = _range_parts(reference, mapping)
        values = [(prefix + '!' if mark else '') + area for area in ranges]
        token.value = values[0] if len(values) == 1 else '(' + ','.join(values) + ')'
    return ''.join(t.value for t in tokens.items)


def _set_text(node, value):
    for child in list(node.childNodes):
        node.removeChild(child)
    node.appendChild(node.ownerDocument.createTextNode(value))


def _patch_formulas(doc, owner, title, mapping):
    # 展开共享公式后再改引用，避免被搬到前面的字段改变相对引用含义。
    shared = {}
    for cell in xml._all(doc, xml.MAIN, 'c'):
        for formula in xml._children(cell, xml.MAIN, 'f'):
            if formula.getAttribute('t') == 'shared' and xml._text(formula):
                shared[formula.getAttribute('si')] = (cell.getAttribute('r'), xml._text(formula))
    for formula in xml._all(doc, xml.MAIN, 'f'):
        expression = xml._text(formula)
        if formula.getAttribute('t') == 'shared':
            if not expression:
                origin, expression = shared[formula.getAttribute('si')]
                expression = Translator('=' + expression, origin=origin).translate_formula(formula.parentNode.getAttribute('r'))[1:]
            for attribute in ('t', 'si', 'ref'):
                if formula.hasAttribute(attribute):
                    formula.removeAttribute(attribute)
        if formula.hasAttribute('ref') and owner == title:
            formula.setAttribute('ref', _reference(formula.getAttribute('ref'), mapping, single=True))
        changed = _formula(expression, owner, title, mapping)
        if changed != xml._text(formula):
            _set_text(formula, changed)
    for name in ('formula', 'formula1', 'formula2'):
        for formula in xml._all(doc, xml.MAIN, name):
            changed = _formula(xml._text(formula), owner, title, mapping)
            if changed != xml._text(formula):
                _set_text(formula, changed)


def _filter(node, mapping):
    old = node.getAttribute('ref')
    left = range_boundaries(old)[0]
    moved = _reference(old, mapping, single=True)
    new_left = range_boundaries(moved)[0]
    node.setAttribute('ref', moved)
    for column in xml._all(node, xml.MAIN, 'filterColumn'):
        index = left + int(column.getAttribute('colId'))
        column.setAttribute('colId', str(mapping.get(index, index) - new_left))


def _patch_sheet(doc, mapping):
    for row in xml._all(doc, xml.MAIN, 'row'):
        cells = xml._children(row, xml.MAIN, 'c')
        for cell in cells:
            cell.setAttribute('r', _reference(cell.getAttribute('r'), mapping, single=True))
            row.removeChild(cell)
        tail = next((node for node in row.childNodes if node.nodeType == node.ELEMENT_NODE), None)
        for cell in sorted(cells, key=lambda c: column_index_from_string(re.match(r'[A-Z]+', c.getAttribute('r'))[0])):
            row.insertBefore(cell, tail)
        if row.hasAttribute('spans'):
            row.removeAttribute('spans')
    for parent in xml._all(doc, xml.MAIN, 'cols'):
        columns = {}
        for node in xml._children(parent, xml.MAIN, 'col'):
            for old in range(int(node.getAttribute('min')), int(node.getAttribute('max')) + 1):
                new = mapping.get(old, old)
                item = node.cloneNode(True)
                item.setAttribute('min', str(new))
                item.setAttribute('max', str(new))
                columns[new] = item
            parent.removeChild(node)
        for column in sorted(columns):
            parent.appendChild(columns[column])
    for tag in ('dimension', 'mergeCell', 'hyperlink', 'sortState', 'sortCondition'):
        for node in xml._all(doc, xml.MAIN, tag):
            node.setAttribute('ref', _reference(node.getAttribute('ref'), mapping, single=True))
    for node in xml._all(doc, xml.MAIN, 'autoFilter'):
        _filter(node, mapping)
    for tag in ('dataValidation', 'conditionalFormatting', 'selection', 'protectedRange', 'ignoredError'):
        for node in xml._all(doc, xml.MAIN, tag):
            if node.hasAttribute('sqref'):
                node.setAttribute('sqref', _reference(node.getAttribute('sqref'), mapping))
    for tag, attribute in (('selection', 'activeCell'), ('pane', 'topLeftCell'), ('sheetView', 'topLeftCell')):
        for node in xml._all(doc, xml.MAIN, tag):
            if node.hasAttribute(attribute):
                node.setAttribute(attribute, _reference(node.getAttribute(attribute), mapping, single=True))


def _patch_related(archive, part, mapping, title, patches):
    for relation in relations(archive, part).values():
        kind = relation.getAttribute('Type').rsplit('/', 1)[-1]
        if kind not in {'drawing', 'comments', 'vmlDrawing', 'table'}:
            continue
        target = xml._resolve(part, relation.getAttribute('Target'))
        before = archive.read(target)
        doc = minidom.parseString(before)
        if kind == 'drawing':
            for anchor in doc.documentElement.childNodes:
                if anchor.nodeType != anchor.ELEMENT_NODE:
                    continue
                starts = xml._children(anchor, xml.XDR, 'from')
                if not starts:
                    continue
                first = xml._children(starts[0], xml.XDR, 'col')[0]
                old = int(xml._text(first)) + 1
                delta = mapping.get(old, old) - old
                for marker in xml._all(anchor, xml.XDR, 'col'):
                    _set_text(marker, str(int(xml._text(marker)) + delta))
        elif kind == 'comments':
            for node in xml._all(doc, xml.MAIN, 'comment'):
                node.setAttribute('ref', _reference(node.getAttribute('ref'), mapping, single=True))
        elif kind == 'vmlDrawing':
            namespace = 'urn:schemas-microsoft-com:office:excel'
            for data in xml._all(doc, namespace, 'ClientData'):
                columns = xml._all(data, namespace, 'Column')
                if not columns:
                    continue
                old = int(xml._text(columns[0])) + 1
                delta = mapping.get(old, old) - old
                _set_text(columns[0], str(old + delta - 1))
                for anchor in xml._all(data, namespace, 'Anchor'):
                    values = [int(v.strip()) for v in xml._text(anchor).split(',')]
                    values[0] += delta
                    values[4] += delta
                    _set_text(anchor, ', '.join(map(str, values)))
        else:
            table = doc.documentElement
            left = range_boundaries(table.getAttribute('ref'))[0]
            table.setAttribute('ref', _reference(table.getAttribute('ref'), mapping, single=True))
            for node in xml._all(doc, xml.MAIN, 'autoFilter'):
                _filter(node, mapping)
            for parent in xml._all(doc, xml.MAIN, 'tableColumns'):
                ordered = sorted(enumerate(xml._children(parent, xml.MAIN, 'tableColumn'), left), key=lambda pair: mapping.get(pair[0], pair[0]))
                for _, column in ordered:
                    parent.appendChild(column)
            for tag in ('sortState', 'sortCondition'):
                for node in xml._all(doc, xml.MAIN, tag):
                    node.setAttribute('ref', _reference(node.getAttribute('ref'), mapping, single=True))
            for tag in ('calculatedColumnFormula', 'totalsRowFormula'):
                for node in xml._all(doc, xml.MAIN, tag):
                    _set_text(node, _formula(xml._text(node), title, title, mapping))
        after = doc.toxml(encoding='utf-8')
        if after != minidom.parseString(before).toxml(encoding='utf-8'):
            patches[target] = after


def normalize_source_columns(workbook, output, *, sheet_name=None):
    """原件不变，已有正确顺序直接复用。只发布写入完整的独立副本。"""
    workbook, output = Path(workbook), Path(output)
    book = load_workbook(workbook, read_only=True, rich_text=True)
    try:
        if sheet_name is not None:
            sheet = book[sheet_name]
        else:
            candidates = [s for s in book if s.title.strip().endswith('数据源') and not any(w in s.title for w in ('评价', '评论'))]
            if len(candidates) > 1:
                raise ValueError('商品数据源页不唯一')
            if not candidates:
                return {'workbook': str(workbook), 'changed': False}
            sheet = candidates[0]
        headers = [c.value for c in sheet[1]]
        order, title = column_order(headers), sheet.title
        titles = book.sheetnames
    finally:
        book.close()
    mapping = {old: new for new, old in enumerate(order, 1)}
    if all(old == new for old, new in mapping.items()):
        return {'workbook': str(workbook), 'changed': False}
    if output.exists() or output.resolve() == workbook.resolve():
        raise ValueError('列调整输出必须是不存在的独立工作簿')
    patches = {}
    with ZipFile(workbook) as archive:
        part = worksheet(archive, title)
        for owner in titles:
            name = worksheet(archive, owner)
            before = archive.read(name)
            doc = minidom.parseString(before)
            original = doc.toxml(encoding='utf-8')
            _patch_formulas(doc, owner, title, mapping)
            if owner == title:
                _patch_sheet(doc, mapping)
            # 其它页中的内部超链接也可能指向源表。
            for link in xml._all(doc, xml.MAIN, 'hyperlink'):
                if link.hasAttribute('location'):
                    link.setAttribute('location', _formula(link.getAttribute('location'), owner, title, mapping))
            if doc.toxml(encoding='utf-8') != original:
                patches[name] = doc.toxml(encoding='utf-8')
        _patch_related(archive, part, mapping, title, patches)
        doc = minidom.parseString(archive.read('xl/workbook.xml'))
        original = doc.toxml(encoding='utf-8')
        for node in xml._all(doc, xml.MAIN, 'definedName'):
            owner = titles[int(node.getAttribute('localSheetId'))] if node.hasAttribute('localSheetId') else None
            _set_text(node, _formula(xml._text(node), owner, title, mapping))
        if doc.toxml(encoding='utf-8') != original:
            patches['xl/workbook.xml'] = doc.toxml(encoding='utf-8')
        if 'xl/calcChain.xml' in archive.namelist():
            sheet_id = next(n.getAttribute('sheetId') for n in xml._all(doc, xml.MAIN, 'sheet') if n.getAttribute('name') == title)
            chain = minidom.parseString(archive.read('xl/calcChain.xml'))
            original = chain.toxml(encoding='utf-8')
            current_id = None
            for cell in xml._all(chain, xml.MAIN, 'c'):
                if cell.hasAttribute('i'):
                    current_id = cell.getAttribute('i')
                if current_id == sheet_id:
                    cell.setAttribute('r', _reference(cell.getAttribute('r'), mapping, single=True))
            if chain.toxml(encoding='utf-8') != original:
                patches['xl/calcChain.xml'] = chain.toxml(encoding='utf-8')
        # 图表系列使用显式页名，保留图表样式及全部媒体部件。
        for name in archive.namelist():
            if not (name.startswith('xl/charts/') and name.endswith('.xml')):
                continue
            doc = minidom.parseString(archive.read(name))
            original = doc.toxml(encoding='utf-8')
            for node in doc.getElementsByTagNameNS('*', 'f'):
                _set_text(node, _formula(xml._text(node), None, title, mapping))
            if doc.toxml(encoding='utf-8') != original:
                patches[name] = doc.toxml(encoding='utf-8')
        output.parent.mkdir(parents=True, exist_ok=True)
        with tempfile.TemporaryDirectory(dir=output.parent) as temporary:
            staged = Path(temporary) / 'columns.xlsx'
            with ZipFile(staged, 'w') as target:
                for info in archive.infolist():
                    target.writestr(copy(info), patches.get(info.filename, archive.read(info.filename)))
            with ZipFile(staged) as checked:
                if checked.testzip() is not None:
                    raise ValueError('列调整后的工作簿压缩包校验失败')
            staged.replace(output)
    return {'workbook': str(output), 'changed': True, 'sheet': title}
