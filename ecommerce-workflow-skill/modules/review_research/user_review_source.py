"""导入用户提供的父体评论，按商品源核验归属并绑定全部原文件指纹。"""
from __future__ import annotations

import argparse
import hashlib
import json
from pathlib import Path
import re
import sys

from openpyxl import load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

SOURCE = 'user_provided_review_export'
MISSING = 'user_review_source_not_provided'
AVAILABILITY = 'source_not_provided'


def sha(path):
    """读取完整文件指纹，导入与每次验收使用同一规则。"""
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


def product_families(workbook):
    """从商品数据源建立子体到父体的映射，未知父体保持未知。"""
    book = load_workbook(workbook, read_only=True, data_only=True)
    try:
        sheets = [s for s in book if s.title.strip().endswith('数据源')
                  and not s.title.strip().endswith(('评价数据源', '评论数据源'))]
        if len(sheets) != 1:
            raise ValueError('必须有唯一的商品数据源')
        rows = sheets[0].iter_rows(values_only=True)
        headers = [str(v or '').strip() for v in next(rows)]
        if 'ASIN' not in headers or '父ASIN' not in headers:
            raise ValueError('商品源需要ASIN和父ASIN列才能核对父体评论')
        result = {}
        for row in rows:
            asin = str(row[headers.index('ASIN')] or '').strip().upper()
            parent = str(row[headers.index('父ASIN')] or '').strip().upper()
            if not asin:
                continue
            if asin in result and result[asin] != parent:
                raise ValueError(f'{asin}的父体记录冲突')
            result[asin] = parent
        return result
    finally:
        book.close()


def read_user_source(path, asin):
    """导入记录与原Excel、父子关系、原始评论归属必须同时有效。"""
    from review_research.sellersprite_web_export import read_web_export

    path = Path(path).resolve()
    data = json.loads(path.read_text(encoding='utf-8-sig'))
    if data.get('source') not in (SOURCE, MISSING) or data.get('asin') != asin:
        raise ValueError('用户评论导入记录与目标商品不符')
    workbook = Path(data['product_workbook'])
    if sha(workbook) != data['product_workbook_sha256']:
        raise ValueError('用户评论导入所依据的商品源已变化')
    families = product_families(workbook)
    if asin not in families:
        raise ValueError('目标ASIN不在商品数据源中')
    if data['source'] == MISSING:
        if data.get('reason') != '本批未提供对应评论源，未进行分析':
            raise ValueError('缺源记录不能伪装为无公开评论或插件无入口')
        return {'schema': 'sellersprite-reviews.v1', 'asin': asin, 'site': data['site'],
                'source': MISSING, 'source_file': str(path), 'source_sha256': sha(path),
                'review_availability': AVAILABILITY, 'review_count': 0, 'headers': [],
                'reviews': [], 'warnings': [data['reason']], 'supporting_files': {}}
    original = Path(data['original_export_file'])
    if sha(original) != data['original_export_sha256']:
        raise ValueError('用户提供的原始评论文件已变化，请重新导入')
    match = re.search(r'\(([A-Z0-9]{10})\)', original.name, re.I)
    parent = data.get('parent_asin')
    if not match or match[1].upper() != parent or (families[asin] or asin) != parent:
        raise ValueError('评论文件父ASIN与目标商品的父子关系不符')
    payload = read_web_export(original, asin, user_import={
        'import_file': str(path), 'declared_count': data['review_count']})
    for review in payload['reviews']:
        raw_asin = review['source_row_asin']
        if raw_asin in families and (families[raw_asin] or raw_asin) != parent:
            raise ValueError(f'原评论ASIN {raw_asin} 属于其它父体，拒绝串商品')
    payload.update(source=SOURCE, source_file=str(path), source_sha256=sha(path),
                   original_export_file=str(original), original_export_sha256=sha(original),
                   parent_asin=parent, site=data['site'])
    for key in ('download_evidence', 'download_evidence_file', 'download_evidence_sha256'):
        payload.pop(key, None)
    return payload


def import_user_source(export, workbook, asin, output, *, site='US'):
    """创建独立导入记录，始终保留用户原表和评论文件。"""
    export, workbook, output = map(lambda p: Path(p).resolve(), (export, workbook, output))
    if output.exists():
        raise ValueError('导入记录输出必须不存在')
    match = re.search(r'\(([A-Z0-9]{10})\)', export.name, re.I)
    if not match:
        raise ValueError('用户评论文件名需要明确的父ASIN')
    book = load_workbook(export, read_only=True, data_only=True)
    try:
        if '评论信息' not in book.sheetnames:
            raise ValueError('用户评论文件缺少评论信息页')
        count = sum(any(v is not None and str(v).strip() for v in row)
                    for row in book['评论信息'].iter_rows(min_row=2, values_only=True))
    finally:
        book.close()
    data = {'source': SOURCE, 'asin': asin, 'parent_asin': match[1].upper(), 'site': site,
            'product_workbook': str(workbook), 'product_workbook_sha256': sha(workbook),
            'original_export_file': str(export), 'original_export_sha256': sha(export),
            'review_count': count}
    return save_import(data, output)


def read_annotated_source(path, asin, source):
    """分析副本仅追加三列，原来源仍由独立导入记录重新核验。"""
    from review_research.sellersprite_web_export import read_web_export

    original = read_user_source(source['source_file'], asin)
    return read_web_export(path, asin, validated_source=original, user_import={
        'import_file': source['source_file'], 'declared_count': original['review_count']})


def save_missing_source(workbook, asin, output, *, site='US'):
    """只记录本批缺源，不能据此宣称平台没有评论。"""
    workbook = Path(workbook).resolve()
    return save_import({'source': MISSING, 'asin': asin, 'site': site,
                        'product_workbook': str(workbook), 'product_workbook_sha256': sha(workbook),
                        'reason': '本批未提供对应评论源，未进行分析'}, Path(output).resolve())


def save_import(data, output):
    """通过原子输出保留校验过的记录，失败时不留下可误用文件。"""
    output = Path(output)
    if output.exists():
        raise ValueError('导入记录输出必须不存在')
    output.parent.mkdir(parents=True, exist_ok=True)
    try:
        with output.open('x', encoding='utf-8') as stream:
            json.dump(data, stream, ensure_ascii=False, indent=2)
        read_user_source(output, data['asin'])
    except Exception:
        output.unlink(missing_ok=True)
        raise
    return output


def main():
    """用户评论导入不连接浏览器，也不要求网页下载凭证。"""
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--export', type=Path)
    parser.add_argument('--workbook', type=Path, required=True)
    parser.add_argument('--asin', required=True)
    parser.add_argument('--output', type=Path, required=True)
    parser.add_argument('--site', default='US')
    args = parser.parse_args()
    if args.export:
        result = import_user_source(args.export, args.workbook, args.asin, args.output, site=args.site)
    else:
        result = save_missing_source(args.workbook, args.asin, args.output, site=args.site)
    print(result)


if __name__ == '__main__':
    main()
