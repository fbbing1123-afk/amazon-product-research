"""核验Amazon明确无公开评论的页面证据，不能用下载失败或空Excel代替。"""
import hashlib
import base64
import json
from datetime import datetime
from pathlib import Path
from urllib.parse import urlparse

from PIL import Image

SOURCE = 'amazon_no_public_reviews_evidence'
AVAILABILITY = 'no_public_reviews'


def is_zero_text(value):
    """允许Amazon懒加载后出现的写评价提示，不接受混有真实评论的区域。"""
    lines=[line.strip() for line in str(value).splitlines() if line.strip()]
    return lines in (['There are 0 customer reviews.'],
        ['Review this product','Share your thoughts with other customers',
         'Write a customer review','There are 0 customer reviews.'])


def read_evidence(path, asin):
    path = Path(path).resolve()
    data = json.loads(path.read_text(encoding='utf-8-sig'))
    if not isinstance(data, dict):
        raise ValueError('无评论证据必须是对象')
    url = urlparse(data.get('page_url', ''))
    observed = datetime.fromisoformat(data.get('observed_at', '').replace('Z', '+00:00'))
    if (data.get('source') != SOURCE or data.get('asin') != asin or data.get('native_asin') != asin
            or url.scheme != 'https' or url.netloc != 'www.amazon.com' or url.fragment
            or url.path != f'/dp/{asin}' or not str(data.get('product_title', '')).strip()
            or type(data.get('declared_count')) is not int or data['declared_count'] != 0
            or not is_zero_text(data.get('reviews_text', ''))
            or observed.tzinfo is None):
        raise ValueError('缺少同一目标商品明确零评论的页面证据')
    image = Path(data.get('screenshot_file', ''))
    if (not image.is_absolute() or not image.is_file()
            or hashlib.sha256(image.read_bytes()).hexdigest() != data.get('screenshot_sha256')):
        raise ValueError('无评论页面截图缺失或指纹变化')
    with Image.open(image) as pixels:
        if min(pixels.size) < 10:
            raise ValueError('无评论页面截图无效')
        pixels.verify()
    return {'schema':'sellersprite-reviews.v1','asin':asin,'site':'US','source':SOURCE,
            'source_file':str(path),'source_sha256':hashlib.sha256(path.read_bytes()).hexdigest(),
            'review_availability':AVAILABILITY,'review_count':0,'headers':[],'reviews':[],
            'translation':{'columns_present':False,'complete':True,'not_applicable':True,
                           'missing_title_rows':[],'missing_body_rows':[]},
            'warnings':['当前目标Amazon页面明确显示0条公开评论；未进行优缺点评价，不代表商品没有问题。'],
            'supporting_files':{str(image.resolve()):data['screenshot_sha256']}}


def main():
    import argparse
    import sys
    sys.path.insert(0,str(Path(__file__).resolve().parents[1]))
    from playwright.sync_api import sync_playwright
    from shared.browser_runtime import assert_project_browser, get_cdp_url
    from shared.amazon_access import goto_amazon
    from shared.browser_tabs import track_task_page, complete_task_page, close_completed_task_page
    from product_research.scripts.capture_sellersprite_categories import screenshot_clip
    from review_research.download_sellersprite_reviews import asin_from_input, now_iso, write_json
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('asins', nargs='+')
    parser.add_argument('--output-dir',type=Path,required=True)
    args=parser.parse_args()
    with sync_playwright() as runtime:
        browser=runtime.chromium.connect_over_cdp(assert_project_browser(get_cdp_url()),timeout=20000)
        context=browser.contexts[0]
        for item in args.asins:
            asin=asin_from_input(item)
            directory=args.output_dir/asin
            directory.mkdir(parents=True,exist_ok=True)
            target=directory/'no-public-reviews.json'
            if target.exists():
                raise FileExistsError('无评论证据已存在，不能覆盖旧观察')
            page=next((p for p in context.pages if urlparse(p.url).path==f'/dp/{asin}'),None)
            if page is None:
                page=track_task_page(context.new_page(),'零评论页面取证')
                goto_amazon(page,f'https://www.amazon.com/dp/{asin}')
            page.bring_to_front()
            page.wait_for_load_state('domcontentloaded',timeout=10000)
            section=page.locator('#reviewsMedley')
            text=section.inner_text(timeout=10000).strip()
            page.wait_for_timeout(1000)
            if not is_zero_text(text) or not is_zero_text(section.inner_text(timeout=5000)):
                raise ValueError(f'{asin} 未明确稳定显示零评论，保留页面继续诊断')
            native_values=set(page.locator('input#ASIN').evaluate_all('nodes=>nodes.map(e=>e.value)'))
            if native_values!={asin}:
                raise ValueError('无评论页选中商品不一致')
            native=asin
            image=directory/'no-public-reviews.png'
            # 页面底部异步推荐可能持续改变布局，不等待整页稳定；按当前区域边界直接取证。
            marker=section.get_by_text('There are 0 customer reviews.',exact=True)
            if marker.count()!=1:
                raise ValueError('零评论原文标记不唯一')
            marker.evaluate("e=>e.scrollIntoView({block:'center'})")
            page.wait_for_timeout(300)
            box=marker.bounding_box(timeout=10000)
            if not box or min(box['width'],box['height'])<10:
                raise ValueError('零评论区域不可见，不能保存页面证据')
            session=context.new_cdp_session(page)
            try:
                session.send('Page.enable')
                metrics=session.send('Page.getLayoutMetrics')
                scroll=page.evaluate('({x:scrollX,y:scrollY})')
                shot=session.send('Page.captureScreenshot',{'format':'png','fromSurface':True,
                    'captureBeyondViewport':True,'clip':screenshot_clip(box,scroll,metrics)})
                image.write_bytes(base64.b64decode(shot['data']))
            finally:
                session.detach()
            write_json(target,{'source':SOURCE,'asin':asin,'native_asin':native,'page_url':page.url,
                'product_title':page.locator('span#productTitle').inner_text(timeout=5000).strip(),
                'observed_at':now_iso(),'reviews_text':text,'declared_count':0,
                'screenshot_file':str(image.resolve()),'screenshot_sha256':hashlib.sha256(image.read_bytes()).hexdigest()})
            read_evidence(target,asin)
            print(str(target.resolve()),flush=True)
            complete_task_page(page)
            close_completed_task_page(page)


if __name__=='__main__':
    main()
