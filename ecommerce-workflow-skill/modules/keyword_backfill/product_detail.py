"""仅为拓展流量词中难判断的商品采集 Amazon 详情页证据。"""
from __future__ import annotations

import json
from pathlib import Path
import re
import tempfile
from urllib.parse import urlparse

from playwright.sync_api import TimeoutError as PlaywrightTimeout, sync_playwright

from shared.amazon_access import amazon_challenge_visible, goto_amazon, pending_amazon_access_page
from shared.asin_collection_links import SITES, normalize_site
from shared.browser_runtime import assert_project_browser, CONFIG_PATH, get_cdp_url
from shared.browser_tabs import close_completed_task_page, complete_task_page, track_task_page
from shared.marketplaces import MARKETPLACES, ensure_amazon_postal_code


def verify_product(page, asin, site):
    """核对网址和购买表单，防止链接跳转或自动选中其它款式。"""
    url = urlparse(page.url)
    domain = SITES[site]["domain"]
    if (url.scheme != "https" or url.hostname not in {domain, "www." + domain}
            or not re.search(rf"/(?:dp|gp/product)/{re.escape(asin)}(?:/|$)", url.path, re.I)):
        raise ValueError(f"详情页站点或商品与 {site} {asin} 不一致")
    values = page.locator("#ASIN").evaluate_all("nodes => nodes.map(node => node.value)")
    if set(values) != {asin}:
        raise ValueError(f"当前选中变体无法确认为 {asin}，不采用该页证据")


def gallery(page):
    """悬停商品缩略图，截取已切换并加载完成的展示图，避开视频和推荐区。"""
    selector = "#main-image-container li.image.item.selected img.a-dynamic-image:visible, #landingImage:visible"
    hero = page.locator(selector).first
    thumbs = page.locator("#altImages li.imageThumbnail:not(.videoThumbnail) img:visible")
    pictures = []
    seen = set()
    for index in range(-1, min(thumbs.count(), 8)):
        try:
            if index >= 0:
                thumbs.nth(index).hover(timeout=1800)
            page.wait_for_function(
                """seen => {
                    const imgs = document.querySelectorAll(
                        '#main-image-container li.image.item.selected img.a-dynamic-image, #landingImage');
                    const photo = Array.from(imgs).find(img => img.getClientRects().length &&
                        getComputedStyle(img).visibility !== 'hidden');
                    return photo && photo.complete && photo.naturalWidth >= 100 &&
                        !seen.includes(photo.currentSrc);
                }""", arg=list(seen), timeout=1800 if index >= 0 else 3500)
            src = hero.evaluate("img => img.currentSrc", timeout=1200)
            if src and src not in seen:
                image = hero.screenshot(timeout=2500)
                if hero.evaluate("img => img.currentSrc", timeout=1200) == src:
                    pictures.append(image)
                    seen.add(src)
        except PlaywrightTimeout:
            # 某张缩略图未切换或延迟加载时继续读其它证据。
            continue
    return pictures


def collect_detail(page, asin, site, directory):
    url = f'https://www.{SITES[site]["domain"]}/dp/{asin}'
    if site in MARKETPLACES:
        goto_amazon(page, url)
        postal = MARKETPLACES[site].postal_code
        if ensure_amazon_postal_code(page, postal)["status"] not in {"success", "already-set"}:
            raise ValueError(f"未能确认 {site} 配送邮编 {postal}，请核实后重试")
    else:
        # 部分 AI 找竞品站点仅有域名配置，沿用当前站点配送设置。
        postal = None
        page.goto(url, wait_until="domcontentloaded", timeout=45000)
    if amazon_challenge_visible(page):
        raise ValueError("详情页需要确认，保留现场")
    page.locator("#productTitle").first.wait_for(state="visible", timeout=15000)
    verify_product(page, asin, site)
    fields = {
        "title": "#productTitle",
        "variant": "#twister .selection, #twister-plus-inline-twister .selection",
        "price": "#corePrice_feature_div .a-price .a-offscreen, #corePriceDisplay_desktop_feature_div .priceToPay .a-offscreen",
        "bullets": "#feature-bullets li",
        "specs": "#productOverview_feature_div tr, #productDetails_techSpec_section_1 tr, "
                 "#productDetails_detailBullets_sections1 tr, #detailBullets_feature_div li",
        "description": "#productDescription",
    }
    data = {"asin": asin, "site": site, "url": url, "postal_code": postal}
    for key, selector in fields.items():
        texts = page.locator(selector).all_inner_texts()
        data[key] = list(dict.fromkeys(" ".join(t.split()) for t in texts if t.strip()))
    pictures = gallery(page)
    verify_product(page, asin, site)
    if not data["title"] or not (pictures or data["bullets"] or data["specs"] or data["description"]):
        raise ValueError(f"{asin} 未读到有效详情，保留页面供补查")
    directory.mkdir(parents=True, exist_ok=True)
    folder = Path(tempfile.mkdtemp(prefix=f"{site}-{asin}-", dir=directory))
    data["images"] = []
    for index, payload in enumerate(pictures, 1):
        target = folder / f"image-{index}.png"
        target.write_bytes(payload)
        data["images"].append(str(target.resolve()))
    report = folder / "detail.json"
    report.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    return {"asin": asin, "detail": str(report.resolve()), "images": data["images"]}


def inspect_product(asin, site, directory):
    site = normalize_site(site)
    if not CONFIG_PATH.is_file():
        raise ValueError("请先运行项目浏览器启动器")
    with sync_playwright() as runtime:
        browser = runtime.chromium.connect_over_cdp(assert_project_browser(get_cdp_url()), timeout=20000)
        context = browser.contexts[0]
        if pending_amazon_access_page(context):
            raise ValueError("项目浏览器有待处理的 Amazon 确认页，先恢复原页")
        page = track_task_page(context.new_page(), f"流量词选款核实 {asin}")
        result = collect_detail(page, asin, site, directory)
        complete_task_page(page)
        close_completed_task_page(page)
        return result
