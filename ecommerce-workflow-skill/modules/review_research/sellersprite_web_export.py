"""读取网页端原声Excel；下载证据、指纹和目标ASIN须同时匹配。"""
import hashlib
from collections import Counter
import json
from pathlib import Path
import re
from urllib.parse import urlparse, parse_qs

from openpyxl import load_workbook

SOURCE = 'sellersprite_web_original_review_export'
REQUIRED = {'评论ID', 'ASIN', '星级', '评论时间', '标题', '内容', '点赞', 'VP评论', 'Vine评论'}
ANALYSIS_HEADERS = ['优点归纳', '差评原因', '分析说明']
DOMAINS = {'US':'amazon.com','CA':'amazon.ca','GB':'amazon.co.uk','UK':'amazon.co.uk',
           'DE':'amazon.de','FR':'amazon.fr','IN':'amazon.in'}


def review_link_from_export_id(value):
    """平台ID保留国家前缀；用可识别的国家和原评论ID生成标准追溯链接。"""
    match = re.fullmatch(r'([A-Z]{2})(R[A-Z0-9]{8,})',str(value or '').strip())
    if not match or match[1] not in DOMAINS:
        return None
    return f'https://www.{DOMAINS[match[1]]}/gp/customer-reviews/{match[2]}'


def read_web_export(path, asin, *, validated_source=None, user_import=None):
    from review_research.download_sellersprite_reviews import (
        asin_from_input, helpful_count, json_value, now_iso, text,
    )
    path = Path(path).resolve()
    asin = asin_from_input(asin)
    origin = None
    if user_import is not None:
        # 用户导入单独记录真实来源，不伪造网页下载凭证。
        proof = user_import
        origin = validated_source
    elif validated_source is not None:
        # 分析副本仅允许追加三列，原字段逐行一致；不能借旧证明换一份材料。
        if validated_source.get('source') != SOURCE or validated_source.get('asin') != asin:
            raise ValueError('网页评论分析副本缺少有效原来源')
        origin = read_web_export(validated_source['source_file'], asin)
        if (origin['source_sha256'] != validated_source.get('source_sha256')
                or origin['download_evidence_sha256'] != validated_source.get('download_evidence_sha256')):
            raise ValueError('网页原评论文件或下载凭证指纹已变化')
        proof = origin['download_evidence']
    else:
        proof_path = path.parent / 'download.json'
        proof = json.loads(proof_path.read_text(encoding='utf-8-sig'))
        if not isinstance(proof, dict):
            raise ValueError('网页评论下载证据必须是对象')
        url = urlparse(proof.get('page_url', ''))
        query = parse_qs(url.query)
        if (proof.get('source') != SOURCE or proof.get('asin') != asin
                or url.scheme != 'https' or url.username is not None or url.password is not None
                or url.netloc != 'www.sellersprite.com' or url.fragment
                or url.hostname != 'www.sellersprite.com'
                or url.path != '/v3/ai-review-analysis/details'
                or query.get('asin') != [asin]
                or len(query.get('list', [])) != 1
                or not re.fullmatch(r'[0-9]+', query['list'][0])
                or type(proof.get('declared_count')) is not int or proof['declared_count'] <= 0
                or not Path(proof.get('source_file', '')).is_absolute()
                or Path(proof.get('source_file', '')).resolve() != path
                or proof.get('source_sha256') != hashlib.sha256(path.read_bytes()).hexdigest()):
            raise ValueError('网页评论下载证据、ASIN或源指纹不匹配')
    book = load_workbook(path, read_only=True, data_only=True)
    try:
        if '评论信息' not in book.sheetnames or 'Note' not in book.sheetnames:
            raise ValueError('网页原声导出页签不完整')
        rows = book['评论信息'].iter_rows(values_only=True)
        headers = [text(x) for x in next(rows, ())]
        if not REQUIRED.issubset(headers) or len(headers) != len(set(headers)):
            raise ValueError('网页原声导出表头缺失或重复')
        if not origin and set(ANALYSIS_HEADERS).intersection(headers):
            raise ValueError('原声来源不能使用已经追加分析列的副本')
        reviews = []
        for row_number, values in enumerate(rows, 2):
            if not any(x is not None and text(x) for x in values):
                continue
            raw = {key:json_value(value) for key,value in zip(headers,values)}
            identifier = re.fullmatch(r'([A-Z]{2})(R[A-Z0-9]{8,})', text(raw['评论ID']))
            if not identifier or identifier[1] not in DOMAINS:
                raise ValueError(f'第{row_number}行评论ID无法识别，不猜测链接')
            country, review_id = identifier.groups()
            rating = raw['星级']
            if isinstance(rating,bool) or rating not in (1,2,3,4,5):
                raise ValueError(f'第{row_number}行星级无效')
            flags = []
            for name in ('VP评论','Vine评论'):
                value = text(raw[name])
                if value not in ('是','否','Y','N',''):
                    raise ValueError(f'第{row_number}行{name}标记无效')
                flags.append(value in ('是','Y'))
            row_asin = text(raw['ASIN']).upper()
            if row_asin and not re.fullmatch(r'[A-Z0-9]{10}',row_asin):
                raise ValueError(f'第{row_number}行ASIN无效')
            translated_title = next((raw[h] for h in headers if h.replace(' ','')=='标题(翻译)'),None)
            translated_body = next((raw[h] for h in headers if h.replace(' ','')=='内容(翻译)'),None)
            reviews.append({'asin':asin,'source_row_asin':row_asin or None,'review_id':review_id,
                'rating':int(rating),'title':text(raw['标题']),'body':text(raw['内容']),
                'title_translated':text(translated_title),'body_translated':text(translated_body),
                'verified':flags[0],'vine':flags[1],'helpful_count':helpful_count(raw['点赞']),
                'date_text':text(raw['评论时间']),'variant':text(raw.get('型号')),'country':country,
                'review_url':review_link_from_export_id(raw['评论ID']),
                'review_url_source':'derived_from_export_country_and_review_id',
                'source_sheet':'评论信息','source_row':row_number,'raw':raw})
        if len(reviews) != proof.get('declared_count') or not reviews:
            raise ValueError('网页导出评论条数与原声区声明不一致或为空')
        if len({r['review_id'] for r in reviews}) != len(reviews):
            raise ValueError('网页评论ID重复')
        if origin:
            if headers != origin['headers'] + ANALYSIS_HEADERS or len(reviews) != origin['review_count']:
                raise ValueError('网页分析副本只允许追加三列')
            if any(any(a['raw'][h] != b['raw'][h] for h in origin['headers'])
                   for a,b in zip(reviews,origin['reviews'])):
                raise ValueError('网页分析副本修改了原始字段')
        present = {h.replace(' ','') for h in headers}
        translation = {'columns_present':{'标题(翻译)','内容(翻译)'}.issubset(present),
            'missing_title_rows':[r['source_row'] for r in reviews if r['title'] and not r['title_translated']],
            'missing_body_rows':[r['source_row'] for r in reviews if r['body'] and not r['body_translated']]}
        translation['complete'] = translation['columns_present'] and not translation['missing_title_rows'] and not translation['missing_body_rows']
        other = sum(r['source_row_asin'] not in (None,asin) for r in reviews)
        warnings = ['使用本批原始评论；平台附带的AI标签未用于本次优缺点分析。']
        if other:
            warnings.append(f'{other}条评论为其它变体，按目标报告归组，原ASIN和型号完整保留；结论仅适用于本批变体样本。')
        if not translation['complete']:
            warnings.append('网页译文不完整，按原文分析。')
        proof_path = (Path(user_import['import_file']) if user_import is not None else
                      Path(origin['download_evidence_file']) if origin else path.parent / 'download.json')
        return {'schema':'sellersprite-reviews.v1','asin':asin,'site':'US','source_sheet':'评论信息',
            'source':SOURCE,'source_file':str(path),'source_sha256':hashlib.sha256(path.read_bytes()).hexdigest(),
            'read_at':now_iso(),'review_count':len(reviews),'headers':headers,'reviews':reviews,
            'translation':translation,'warnings':warnings,'download_evidence':proof,
            'download_evidence_file':str(proof_path),
            'download_evidence_sha256':hashlib.sha256(proof_path.read_bytes()).hexdigest(),
            'blank_source_asin_count':sum(r['source_row_asin'] is None for r in reviews),
            'rating_counts':dict(Counter(str(r['rating']) for r in reviews)),
            'verified_count':sum(r['verified'] for r in reviews),'vine_count':sum(r['vine'] for r in reviews),
            'trusted_count':sum(r['verified'] or r['vine'] for r in reviews),
            'all_amazon_reviews_confirmed':False,'other_asin_count':other}
    finally:
        book.close()
