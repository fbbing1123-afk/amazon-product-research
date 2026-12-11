"""按用户约定记录插件无下载入口；不将其伪称为原生零评论证据。"""
import hashlib
import json
from datetime import datetime, timezone
from pathlib import Path
from urllib.parse import urlparse
from shared.product_identity import site_from_product_url

SOURCE = 'sellersprite_no_review_download_entry'
AVAILABILITY = 'no_download_entry'


def read_notice(path, asin):
    """重读本批入口观察记录，来源原因为插件无入口，而非评论条数为零。"""
    path = Path(path).resolve()
    data = json.loads(path.read_text(encoding='utf-8-sig'))
    if not isinstance(data, dict):
        raise ValueError('插件入口观察记录必须是对象')
    url = urlparse(data.get('page_url', ''))
    observed = datetime.fromisoformat(data.get('observed_at', '').replace('Z', '+00:00'))
    site = site_from_product_url(data.get('page_url', ''))
    if (data.get('source') != SOURCE or data.get('asin') != asin or data.get('plugin_asin') != asin
            or url.scheme != 'https' or url.path != f'/dp/{asin}'
            or url.fragment or data.get('plugin_ready') is not True
            or type(data.get('entry_count')) is not int or data['entry_count'] != 0
            or observed.tzinfo is None):
        raise ValueError('缺少目标商品插件正常但无评论下载入口的记录')
    return {'schema':'sellersprite-reviews.v1', 'asin':asin, 'site':site, 'source':SOURCE,
            'source_file':str(path), 'source_sha256':hashlib.sha256(path.read_bytes()).hexdigest(),
            'review_availability':AVAILABILITY, 'review_count':0, 'headers':[], 'reviews':[],
            'translation':{'columns_present':False, 'complete':True, 'not_applicable':True,
                           'missing_title_rows':[], 'missing_body_rows':[]},
            'warnings':['插件无评论下载入口，按用户约定显示“无评论”；未核实Amazon公开评论数量。'],
            'supporting_files':{}}


def save_notice(asin, page_url, destination):
    """仅由已核对商品、邮编及正常插件的下载入口调用，不额外截图或打开评论区。"""
    destination = Path(destination)
    destination.mkdir(parents=True, exist_ok=True)
    path = destination / 'no-review-download-entry.json'
    data = {'source':SOURCE, 'asin':asin, 'plugin_asin':asin, 'page_url':page_url,
            'observed_at':datetime.now(timezone.utc).isoformat(), 'plugin_ready':True, 'entry_count':0}
    with path.open('x', encoding='utf-8') as stream:
        json.dump(data, stream, ensure_ascii=False, indent=2)
    payload = read_notice(path, asin)
    return {key:payload[key] for key in ('asin','source_file','source_sha256','review_count','translation','warnings')} | {
        'status':AVAILABILITY}
