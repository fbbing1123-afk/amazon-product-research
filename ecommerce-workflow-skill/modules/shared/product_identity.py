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


def title_for_site(value, site):
    """仅更新竞品标题的站点标记，保留ASIN、富文本分段和字体。"""
    from copy import deepcopy
    from openpyxl.cell.rich_text import CellRichText, TextBlock
    site=get_marketplace(site).code
    pattern=r'(?<=竞品分析)-(?:US|UK|DE|FR|CA)(?=[：:])'
    if isinstance(value, CellRichText):
        result=deepcopy(value)
        updated=re.sub(pattern,'-'+site,str(value),count=1)
        offset=0
        for index,item in enumerate(result):
            original=item.text if isinstance(item, TextBlock) else str(item)
            replacement=updated[offset:offset+len(original)]
            if isinstance(item, TextBlock):
                item.text=replacement
            else:
                result[index]=replacement
            offset+=len(original)
        return result
    return re.sub(pattern,'-'+site,str(value),count=1)
