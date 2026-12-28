"""只读重建本批评论和评价，验收完整来源及报告内容，兼容最终单元格图片。"""
from __future__ import annotations

import json
from pathlib import Path

from openpyxl import load_workbook


def load_analyses(paths):
    """按分析文件所在目录解析相对源路径，来源指纹仍由验收模块重算。"""
    results = []
    for item in paths:
        path = Path(item).resolve()
        result = json.loads(path.read_text(encoding='utf-8-sig'))
        source = Path(result['source_file'])
        result['source_file'] = str(source if source.is_absolute() else path.parent / source)
        results.append(result)
    return results


def validate_sources(path, analyses, *, allow_missing_sources=False):
    """重读所有原文件，比对完整源页、证据和每款优缺点，不能凭占位文字通过。"""
    from competitor_analysis.merge_review_sources import merged_data, validate_merged, verify_analysis
    from competitor_analysis.sellersprite_review_analysis import locate_cells
    from competitor_analysis.review_mentions import report_points

    if not analyses:
        raise ValueError('缺少本批评价分析文件，无法核验评论来源；请提供 --analyses')
    checked = []
    for analysis in analyses:
        packet, result = verify_analysis(analysis)
        if packet.get('review_availability') == 'source_not_provided' and not allow_missing_sources:
            raise ValueError(f"{packet['asin']} 未提供评论源，只能交付明确标注的局部重跑结果")
        if packet['source_review_count'] <= 0 and packet.get('review_availability') not in ('no_public_reviews', 'no_download_entry', 'source_not_provided'):
            raise ValueError(f"{packet['asin']} 原始评论导出为空，不能判定评价完成")
        checked.append(result)
    # 复用合并模块的同一数据契约；只生成期望值，不再写入报告。
    headers, records, counts = merged_data(path, checked, allow_existing=True)
    book = load_workbook(path, rich_text=True)
    try:
        sources = [s for s in book if s.title.strip().endswith(('评价数据源', '评论数据源'))]
        if len(sources) != 1 or sources[0].title != '评价数据源':
            raise ValueError('必须有唯一且名为“评价数据源”的工作表')
        for analysis in checked:
            name, cells = locate_cells(path, analysis['asin'])
            for kind, coordinate in cells.items():
                actual = str(book[name][coordinate].value or '').strip()
                if actual != '\n'.join(report_points(analysis, kind)):
                    raise ValueError(f"{analysis['asin']} {coordinate} 与本批已校验评价不一致")
    finally:
        book.close()
    validate_merged(path, headers, records)
    return {'products': len(counts), 'reviews': len(records), 'sources': len(checked)}
