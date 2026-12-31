"""解析已配置站点的商品身份，不用美国站地址替代其它站点。"""
import re
from urllib.parse import urlparse

from shared.marketplaces import MARKETPLACES, get_marketplace


def product_asin(value):
    value = str(value).strip()
    if re.fullmatch(r'[A-Z0-9]{10}', value, re.I):
        return value.upper()
    parsed = urlparse(value)
    hosts = {host for site in MARKETPLACES.values() for host in (site.amazon_domain, 'www.'+site.amazon_domain)}
    match = re.search(r'/(?:dp|gp/product)/([A-Z0-9]{10})(?:/|$)', parsed.path, re.I)
    if parsed.scheme not in ('http', 'https') or parsed.hostname not in hosts or parsed.username or parsed.password or not match or parsed.port not in (None, 80 if parsed.scheme == 'http' else 443):
        raise ValueError('不是已配置Amazon站点的商品链接或十位ASIN')
    return match[1].upper()


def product_url(asin, site='US'):
    return f'{get_marketplace(site).amazon_base_url}/dp/{product_asin(asin)}'


def site_from_product_url(value):
    product_asin(value)
    host = urlparse(value).hostname
    if host is None:
        raise ValueError('需要实际商品网址才能识别站点')
    return next(site.code for site in MARKETPLACES.values() if host in (site.amazon_domain, 'www.'+site.amazon_domain))


def resolve_product_site(items=(), site=None, workbook=None):
    """统一独立入口的站点推断，并拒绝把其它站点商品链接悄悄改写。"""
    linked_sites = {site_from_product_url(v) for v in items if not re.fullmatch(r'[A-Z0-9]{10}', str(v).strip(), re.I)}
    if len(linked_sites) > 1:
        raise ValueError('商品链接混用多个站点，请按站点分别运行')
    selected = get_marketplace(site).code if site else None
    if selected is None and workbook is not None:
        from openpyxl import load_workbook
        from shared.asin_collection_links import infer_workbook_site
        book = load_workbook(workbook, read_only=True, data_only=True)
        try:
            inferred, origin = infer_workbook_site(book)
            if origin != 'default_us':
                selected = get_marketplace(inferred).code
        finally:
            book.close()
    selected = selected or next(iter(linked_sites), 'US')
    if linked_sites and linked_sites != {selected}:
        raise ValueError('商品链接站点与本批站点不一致')
    return selected


def title_for_site(value, site):
    """仅更新竞品标题的站点标记，保留ASIN、富文本分段和字体。"""
    from copy import deepcopy
    from openpyxl.cell.rich_text import CellRichText, TextBlock
    from shared.asin_collection_links import SITES, normalize_site
    try:
        site=get_marketplace(site).code
    except ValueError:
        site=normalize_site(site)
    pattern=r'竞品分析\s*[-–—]\s*('+'|'.join(SITES)+r')(?=\s*[：:])'
    original_text=str(value)
    match=re.search(pattern,original_text,re.I)
    if match:
        start,end=match.span(1)
        replacement=site
    else:
        heading=re.search(r'竞品分析(?=\s*[：:])',original_text)
        if not heading:
            return deepcopy(value)
        start=end=heading.end()
        replacement='-'+site
    if isinstance(value, CellRichText):
        result=deepcopy(value)
        offset=0
        inserted=False
        for index,item in enumerate(result):
            original=item.text if isinstance(item, TextBlock) else str(item)
            right=offset+len(original)
            # 仅替换命中的文字片段，长度变化不能截断后面的ASIN。
            if right>start and offset<end or (start==end and offset<=start<right):
                prefix=original[:max(0,start-offset)]
                suffix=original[max(0,end-offset):]
                middle=replacement if not inserted else ''
                inserted=True
                if isinstance(item,TextBlock):item.text=prefix+middle+suffix
                else:result[index]=prefix+middle+suffix
            offset+=len(original)
        return result
    return original_text[:start]+replacement+original_text[end:]
