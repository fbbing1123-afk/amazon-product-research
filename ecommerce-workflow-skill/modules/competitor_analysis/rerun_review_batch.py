"""在已有成品上安全重跑评价，局部更新文本与唯一源页，保留WPS图片和原格式。"""
from __future__ import annotations

import argparse
from copy import copy
import json
from pathlib import Path
import re
import sys
import tempfile
from xml.dom import minidom
from zipfile import ZipFile

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from competitor_analysis.annotate_review_export import children, worksheet_part
from competitor_analysis.fill_review_batch import format_summary
from competitor_analysis.merge_review_sources import merged_data, sheet_xml, verify_analysis
from competitor_analysis.populate_basics import find_label_row
from competitor_analysis.review_mentions import report_points
from competitor_analysis.sellersprite_review_analysis import locate_cells, patch_cell
from shared.review_completion import validate_sources


def rerun_batch(workbook, output, analyses, summary, *, allow_missing_sources=False):
    """写入前后都重读评论证据，不使用语义缓存或临时关键词归纳。"""
    workbook, output = Path(workbook).resolve(), Path(output).resolve()
    if output.exists() or output == workbook:
        raise ValueError('输出必须为不存在的独立文件')
    checked = [verify_analysis(a)[1] for a in analyses]
    missing = [a['asin'] for a in checked if a.get('review_availability') == 'source_not_provided']
    if missing and not allow_missing_sources:
        raise ValueError('缺少评论源，不能作为完整分析交付。局部重跑须明确允许并在表中标注缺源')
    headers, records, counts = merged_data(workbook, checked, allow_existing=True)
    book = load_workbook(workbook, rich_text=True)
    try:
        sources = [s for s in book if s.title.strip().endswith(('评价数据源', '评论数据源'))]
        if len(sources) != 1 or sources[0].title != '评价数据源':
            raise ValueError('重跑要求已有唯一评价数据源页')
        source_sheet = sources[0]
        # 沿用原表已经存在的样式编号，不重写styles.xml或丢失单元格边框。
        header_style = source_sheet['A1'].style_id
        body_style = source_sheet['A2'].style_id
        link_style = next((c.style_id for row in source_sheet for c in row if c.hyperlink), body_style)
        competitor = next(s for s in book if s.title.strip().endswith('竞品分析'))
        summary_cell = competitor.cell(find_label_row(competitor, '总结及改进方式'), 3).coordinate
        competitor_name = competitor.title
    finally:
        book.close()
    output.parent.mkdir(parents=True, exist_ok=True)
    with ZipFile(workbook) as archive, tempfile.TemporaryDirectory(dir=output.parent) as temporary:
        part = worksheet_part(archive, competitor_name)
        source_part = worksheet_part(archive, '评价数据源')
        source_rel = str(Path(source_part).parent / '_rels' / (Path(source_part).name + '.rels')).replace('\\', '/')
        old_source = minidom.parseString(archive.read(source_part))
        old_source.documentElement.setAttribute('xmlns:r', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')
        if any(children(old_source.documentElement, name) for name in ('drawing', 'legacyDrawing', 'tableParts')):
            raise ValueError('评价数据源含原生对象，不能静默覆盖')
        if source_rel in archive.namelist():
            old_rels = minidom.parseString(archive.read(source_rel))
            if any(not r.getAttribute('Type').endswith('/hyperlink')
                   for r in children(old_rels.documentElement, 'Relationship')):
                raise ValueError('评价数据源含非评论链接关系，需定点处理')
        xml = archive.read(part).decode('utf-8')
        for analysis in checked:
            name, cells = locate_cells(workbook, analysis['asin'])
            if name != competitor_name:
                raise ValueError('竞品页定位不一致')
            for kind, coordinate in cells.items():
                xml = patch_cell(xml, coordinate, '\n'.join(report_points(analysis, kind)))
        xml = patch_cell(xml, summary_cell, format_summary(summary))
        new_source, relationships = sheet_xml(headers, records, [body_style, header_style, link_style])
        source_xml = minidom.parseString(new_source)
        # 只更新评论数据和筛选，保留原页视图、打印设置及其它原生属性。
        replace_names = ('dimension', 'sheetData', 'autoFilter', 'hyperlinks')
        for name in replace_names:
            old_nodes = children(old_source.documentElement, name)
            new_nodes = children(source_xml.documentElement, name)
            if old_nodes and new_nodes:
                old_source.documentElement.replaceChild(old_source.importNode(new_nodes[0], True), old_nodes[0])
            elif old_nodes:
                old_source.documentElement.removeChild(old_nodes[0])
            elif new_nodes:
                before = next((n for n in old_source.documentElement.childNodes
                               if n.nodeType == n.ELEMENT_NODE and n.localName in
                               ('pageMargins', 'pageSetup', 'headerFooter', 'extLst')), None)
                old_source.documentElement.insertBefore(old_source.importNode(new_nodes[0], True), before)
        # 新来源列按原有对应列样式显示，其余报告页的尺寸和样式完全保留。
        cols = children(old_source.documentElement, 'cols')
        if cols:
            old_source.documentElement.replaceChild(
                old_source.importNode(children(source_xml.documentElement, 'cols')[0], True), cols[0])
        last_col = get_column_letter(len(headers))
        book_xml = archive.read('xl/workbook.xml').decode('utf-8')
        book_xml = re.sub(r"('?评价数据源'?!)\$A\$1:\$[A-Z]+\$\d+",
                          lambda m: f'{m[1]}$A$1:${last_col}${len(records)+1}', book_xml)
        patches = {part: xml.encode('utf-8'), source_part: old_source.toxml(encoding='utf-8'),
                   source_rel: relationships, 'xl/workbook.xml': book_xml.encode('utf-8')}
        staged = Path(temporary) / 'checked.xlsx'
        with ZipFile(staged, 'w') as target:
            for info in archive.infolist():
                target.writestr(copy(info), patches.get(info.filename, archive.read(info.filename)))
            for name, data in patches.items():
                if name not in archive.namelist():
                    target.writestr(name, data)
        with ZipFile(staged) as saved:
            if saved.testzip():
                raise ValueError('重跑成品ZIP损坏')
            if any(saved.read(n) != archive.read(n) for n in archive.namelist() if n not in patches):
                raise ValueError('修改了评价范围以外的原生部件')
        metrics = validate_sources(staged, checked, allow_missing_sources=allow_missing_sources)
        saved = load_workbook(staged, read_only=True, data_only=False)
        try:
            if saved[competitor_name][summary_cell].value != format_summary(summary):
                raise ValueError('总结保存后不一致')
        finally:
            saved.close()
        staged.replace(output)
    return {'output': str(output), **metrics, 'missing_sources': missing,
            'status': 'partial_missing_sources' if missing else 'completed', 'source_counts': counts}


def main():
    """已有WPS嵌图报告用此入口，避免openpyxl整体重存成品。"""
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--workbook', type=Path, required=True)
    parser.add_argument('--output', type=Path, required=True)
    parser.add_argument('--analyses', type=Path, nargs='+', required=True)
    parser.add_argument('--summary', type=Path, required=True)
    parser.add_argument('--allow-missing-sources', action='store_true')
    args = parser.parse_args()
    result = rerun_batch(args.workbook, args.output,
                         [json.loads(p.read_text(encoding='utf-8-sig')) for p in args.analyses],
                         args.summary.read_text(encoding='utf-8-sig'),
                         allow_missing_sources=args.allow_missing_sources)
    print(json.dumps(result, ensure_ascii=False))


if __name__ == '__main__':
    main()
