"""统一品牌的来源优先级与可选模板行，不把卖家名称当商品品牌。"""
import re


def normalize_brand(value):
    """保留真实品牌拼写；不把空值、占位或非文字当成品牌。"""
    if not isinstance(value,str): return None
    value=re.sub(r'\s+',' ',value).strip()
    return None if value.casefold() in ('','/','-','--','n/a','none','null','暂无','无数据') else value


def brand_from_byline(text):
    """只解析亚马逊明确的品牌栏/品牌店铺文案，不猜商品标题。"""
    value=normalize_brand(text)
    if not value: return None
    for pattern in (r'Brand\s*[:：]\s*(.+)',r'Visit the (.+) Store'):
        match=re.fullmatch(pattern,value,re.I)
        if match: return normalize_brand(match[1])
    return None


def resolve_brand(record,fallback=None):
    """源表品牌优先，缺失才使用同款网页证据；未知明确标注。"""
    value=normalize_brand(record.get('品牌'))
    if value: return value
    if isinstance(fallback,dict): fallback=fallback.get('value')
    return normalize_brand(fallback) or '页面未明确品牌'


def fill_brand_row(sheet,column,record,fallback=None):
    """品牌行按标签定位；旧模板没有该行时不插行、不改变布局。"""
    matches=[c for row in sheet.iter_rows(min_col=1,max_col=2) for c in row if str(c.value or '').strip()=='品牌']
    if len(matches)>1: raise ValueError('品牌行标签不唯一')
    if matches: sheet.cell(matches[0].row,column).value=resolve_brand(record,fallback)


async def collect_brand(page,asin,candidates):
    """复用当前商品页，先消费源字段，缺失时只看明确的品牌文案。"""
    from shared.product_identity import product_asin as asin_from_input
    if asin_from_input(page.url)!=asin: raise ValueError('品牌网页ASIN与目标不符')
    values=[item for item in candidates if normalize_brand(item.get('value'))]
    if len({item['value'] for item in values})>1:
        return {'value':None,'source':'conflict','label':'品牌'}
    if values: return dict(values[0])
    byline=page.locator('#bylineInfo')
    raw=' '.join(await byline.all_inner_texts()) if await byline.count() else ''
    return {'value':brand_from_byline(raw),'raw':raw,'label':'品牌','source':'amazon_product_page',
        'page_url':page.url,'asin':asin}
