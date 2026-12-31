from __future__ import annotations

import re
import json
import math
import time
import unicodedata
import urllib.parse
from dataclasses import dataclass
from pathlib import Path
from typing import Any


@dataclass(frozen=True)
class Marketplace:
    code: str
    seller_sprite_labels: tuple[str, ...]
    amazon_domain: str
    postal_code: str
    currency_symbol: str
    currency_code: str = "USD"
    currency_name: str = "美元"

    @property
    def amazon_base_url(self) -> str:
        return f"https://www.{self.amazon_domain}"

    @property
    def amazon_account_url(self) -> str:
        return f"{self.amazon_base_url}/gp/css/homepage.html"

    def amazon_search_url(self, keyword: str) -> str:
        return f"{self.amazon_base_url}/s?k={urllib.parse.quote(keyword)}"


# 启动器、集合链接和全部采集模块共用同一份站点资料。
SITE_RULES = json.loads((Path(__file__).resolve().parents[2] / "resources/asin_collection_sites.json").read_text(encoding="utf-8"))["sites"]
MARKETPLACES = {
    code: Marketplace(code, (item["label"] + "站", item["label"], *[a for a in item.get("aliases", []) if re.search(r"[\u4e00-\u9fff]", a)]),
                      item["domain"], item["postal_code"], item["currency_symbol"], item["currency_code"], item["currency_name"])
    for code, item in SITE_RULES.items()
}
SITE_ALIASES = {
    alias.upper(): code for code, item in SITE_RULES.items()
    for alias in (code, item["label"], item["label"] + "站", item["domain"], "www." + item["domain"], *item.get("aliases", []))
}


def parse_market_number(value, site=None):
    """读取导出的精确数字及本币金额，不把区间、缺值或无穷值当作零。"""
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value) if math.isfinite(value) else None
    text = unicodedata.normalize("NFKC", str(value)).strip()
    tokens = {m.currency_symbol for m in MARKETPLACES.values()} | {m.currency_code for m in MARKETPLACES.values()} | {"US$", "CNY", "￥", "Rs.", "円"}
    token_pattern = "|".join(re.escape(t) for t in sorted(tokens, key=len, reverse=True))
    text = re.sub(rf"^(?:{token_pattern})\s*|\s*(?:{token_pattern})$", "", text, flags=re.I)
    text = re.sub(r"\s+", "", text)
    if not re.fullmatch(r"[+-]?\d[\d.,]*", text):
        return None
    comma_decimal = site is not None and get_marketplace(site).code in {"DE", "FR", "IT", "ES", "BR"}
    if "," in text and "." in text:
        text = text.replace(".", "").replace(",", ".") if text.rfind(",") > text.rfind(".") else text.replace(",", "")
    elif "," in text:
        if text.count(",") == 1 and len(text.rsplit(",", 1)[1]) in (1, 2):
            text = text.replace(",", ".")
        elif re.fullmatch(r"[+-]?\d{1,3}(?:,\d{3})+", text) or re.fullmatch(r"[+-]?\d{1,2}(?:,\d{2})*,\d{3}", text):
            text = text.replace(",", "")
        else:
            return None
    elif comma_decimal and re.fullmatch(r"[+-]?\d{1,3}(?:\.\d{3})+", text):
        text = text.replace(".", "")
    try:
        result = float(text)
        return result if math.isfinite(result) else None
    except ValueError:
        return None


def parse_amazon_rating(value):
    """按页面的五星评分句式读取分值，保留无法识别的空值。"""
    text = unicodedata.normalize('NFKC', str(value if value is not None else '')).strip()
    number = r'(?<![\d.,])([0-5](?:[.,]\d+)?)(?![\d.,])'
    patterns = (
        rf'{number}\s*(?:out of|von|sur|su|de)\s*5',
        rf'5\s*つ星のうち\s*{number}',
        rf'{number}\s*(?:颗星|顆星).*?5\s*(?:颗星|顆星)',
    )
    for pattern in patterns:
        match = re.search(pattern, text, re.I)
        if match:
            rating = float(match[1].replace(',', '.'))
            return rating if 0 <= rating <= 5 else None
    return None


def parse_amazon_review_count(value):
    """评分总数兼容各站分组符，区间和缩略数量不冒充精确值。"""
    text = unicodedata.normalize('NFKC', str(value if value is not None else '')).strip()
    if re.search(r'[+~≈<>～]|\d\s*[-–—]\s*\d|\d\s*[kKmM万億亿]', text):
        return None
    parts = re.findall(r'\d+(?:[,.\s]\d+)*', text)
    if len(parts) != 1:
        return None
    digits = parts[0].strip()
    if not re.fullmatch(r'\d+|\d{1,3}(?:[,\.\s]\d{3})+|\d{1,2}(?:,\d{2})*,\d{3}', digits):
        return None
    return int(re.sub(r'\D', '', digits))


def normalize_site_code(value: str | None) -> str:
    raw = str(value or "US").strip()
    code = SITE_ALIASES.get(raw.upper(), SITE_ALIASES.get(raw, raw.upper()))
    if code not in MARKETPLACES:
        supported = ", ".join(sorted(MARKETPLACES))
        raise ValueError(f"Unsupported marketplace site '{value}'. Supported sites: {supported}")
    return code


def get_marketplace(value: str | None) -> Marketplace:
    return MARKETPLACES[normalize_site_code(value)]


def amazon_domains() -> tuple[str, ...]:
    return tuple(sorted({marketplace.amazon_domain for marketplace in MARKETPLACES.values()}))


def amazon_host_matches(host: str | None, marketplace: Marketplace) -> bool:
    normalized = (host or "").lower()
    return normalized in {marketplace.amazon_domain, f"www.{marketplace.amazon_domain}"}


def url_belongs_to_amazon(url: str, domains: tuple[str, ...] | None = None) -> bool:
    host = (urllib.parse.urlparse(str(url or "")).hostname or "").lower()
    return any(host in {domain, f"www.{domain}"} for domain in (domains or amazon_domains()))


def normalize_amazon_url(url: str, site: str | None) -> str:
    marketplace = get_marketplace(site)
    text = str(url or "").strip()
    if not text:
        return text
    if text.startswith("/"):
        return f"{marketplace.amazon_base_url}{text}"
    parsed = urllib.parse.urlparse(text)
    if parsed.scheme not in {"http", "https"}:
        return text
    host = (parsed.hostname or "").lower()
    if not amazon_host_matches(host, marketplace):
        raise ValueError(
            f"Amazon URL marketplace mismatch: target site is {marketplace.code} ({marketplace.amazon_domain}), "
            f"but workbook URL uses {host or text}."
        )
    return text


def ensure_sellersprite_site(page: Any, site: str | None) -> dict[str, str]:
    marketplace = get_marketplace(site)
    target_labels = marketplace.seller_sprite_labels
    all_labels = tuple(label for item in MARKETPLACES.values() for label in item.seller_sprite_labels)

    # 切换站点或刚打开工具页时，页面可能仍在进行一次前端导航；先等 DOM 稳定再读取站点控件。
    try:
        page.wait_for_load_state("domcontentloaded", timeout=15_000)
    except Exception:
        pass

    selector_script = r"""({targetLabels, allLabels, targetSite, openSelector}) => {
          const normalize = (text) => String(text || '').replace(/\s+/g, ' ').trim();
          const isVisible = (el) => {
            if (!el) return false;
            const style = getComputedStyle(el);
            const rect = el.getBoundingClientRect();
            return style.display !== 'none' && style.visibility !== 'hidden' && rect.width > 0 && rect.height > 0;
          };
          const keywordInput = [...document.querySelectorAll('input, textarea')].find(el =>
            isVisible(el) && /ASIN|关键词|keyword/i.test(el.getAttribute('placeholder') || '')
          );
          const inputRect = keywordInput?.getBoundingClientRect();
          const marketSelect = document.querySelector('.market-select');
          const marketInput = marketSelect?.querySelector('input.el-input__inner');
          if (marketSelect && isVisible(marketSelect) && marketInput && isVisible(marketInput)) {
            const currentText = normalize(marketInput.value || marketInput.getAttribute('value'));
            const currentIcon = marketSelect.querySelector('use')?.getAttribute('xlink:href') || '';
            const iconSite = currentIcon.replace(/^#icon-/, '').toUpperCase();
            if (currentText ? targetLabels.some(label => currentText === label || currentText.startsWith(label + ' ')) : iconSite === targetSite) {
              return { status: 'already-set', current: currentText || iconSite };
            }
            if (!openSelector) return { status: 'mismatch', current: currentText || iconSite };
            const trigger = marketInput.closest('.el-select, .el-input, .market-select') || marketInput;
            trigger.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, cancelable: true, view: window }));
            trigger.dispatchEvent(new MouseEvent('mouseup', { bubbles: true, cancelable: true, view: window }));
            trigger.click();
            return { status: 'opened', current: currentText || iconSite };
          }
          // 兼容卖家精灵新版：站点选择器不再带 .market-select 外层，直接使用可见的 el-input。
          const standaloneMarketInput = [...document.querySelectorAll('input.el-input__inner')]
            .find(el => {
              if (!isVisible(el)) return false;
              const currentText = normalize(el.value || el.getAttribute('value'));
              return allLabels.some(label => currentText === label || currentText.startsWith(label + ' '));
            });
          if (standaloneMarketInput) {
            const currentText = normalize(standaloneMarketInput.value || standaloneMarketInput.getAttribute('value'));
            if (targetLabels.some(label => currentText === label || currentText.startsWith(label + ' '))) {
              return { status: 'already-set', current: currentText };
            }
            if (!openSelector) return { status: 'mismatch', current: currentText };
            const trigger = standaloneMarketInput.closest('.el-select, [role="combobox"], .el-input') || standaloneMarketInput;
            trigger.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, cancelable: true, view: window }));
            trigger.dispatchEvent(new MouseEvent('mouseup', { bubbles: true, cancelable: true, view: window }));
            trigger.click();
            return { status: 'opened', current: currentText };
          }
          const candidates = [...document.querySelectorAll('input, .el-select, [role="combobox"], [class*="site" i], button, div, span')]
            .filter(isVisible)
            .map(el => ({ el, text: normalize(el.value || el.innerText || el.textContent), rect: el.getBoundingClientRect() }))
            .filter(item => allLabels.some(label => item.text === label || item.text.startsWith(label + ' ')))
            .filter(item => !inputRect || (Math.abs(item.rect.top - inputRect.top) < 120 && item.rect.left < inputRect.left));
          candidates.sort((a, b) => (a.rect.width * a.rect.height) - (b.rect.width * b.rect.height));
          const current = candidates[0];
          if (!current) return { status: 'not-found', current: '' };
          if (targetLabels.some(label => current.text === label || current.text.startsWith(label + ' '))) {
            return { status: 'already-set', current: current.text };
          }
          if (!openSelector) return { status: 'mismatch', current: current.text };
          const trigger = current.el.closest('.el-select, [role="combobox"], button, [class*="site" i]') || current.el;
          trigger.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, cancelable: true, view: window }));
          trigger.dispatchEvent(new MouseEvent('mouseup', { bubbles: true, cancelable: true, view: window }));
          trigger.click();
          return { status: 'opened', current: current.text };
        }"""

    def read_selector(open_selector):
        for attempt in range(4):
            try:
                return page.evaluate(selector_script, {
                    "targetLabels": list(target_labels), "allLabels": list(all_labels),
                    "targetSite": marketplace.code, "openSelector": open_selector,
                })
            except Exception as exc:
                error_text = str(exc)
                is_navigation_race = any(
                    marker in error_text
                    for marker in (
                        "Execution context was destroyed",
                        "navigation",
                        "Target page, context or browser has been closed",
                    )
                )
                if not is_navigation_race or attempt == 3:
                    raise
                try:
                    page.wait_for_load_state("domcontentloaded", timeout=15_000)
                except Exception:
                    pass
                page.wait_for_timeout(700 + attempt * 300)

    state = read_selector(True)
    if state.get("status") == "already-set":
        return {"status": "already-set", "site": marketplace.code, "label": str(state.get("current") or "")}
    if state.get("status") == "not-found":
        raise RuntimeError("Could not find the SellerSprite marketplace selector near the keyword/ASIN input.")

    page.wait_for_timeout(500)
    pattern = re.compile(rf"^\s*(?:{'|'.join(re.escape(label) for label in target_labels)})\s*$")
    options = page.locator('[role="option"], .el-select-dropdown__item, .el-dropdown-menu__item, li')
    clicked = False
    for index in range(options.count() - 1, -1, -1):
        option = options.nth(index)
        try:
            if option.is_visible(timeout=300) and pattern.match(option.inner_text(timeout=500).strip()):
                option.click(timeout=5000)
                clicked = True
                break
        except Exception:
            continue
    if not clicked:
        candidates = page.get_by_text(pattern)
        for index in range(candidates.count() - 1, -1, -1):
            candidate = candidates.nth(index)
            try:
                if candidate.is_visible(timeout=300):
                    candidate.click(timeout=5000)
                    clicked = True
                    break
            except Exception:
                continue
    if not clicked:
        raise RuntimeError(f"SellerSprite marketplace option was not found: {target_labels[0]}")
    try:
        page.wait_for_load_state("domcontentloaded", timeout=15_000)
    except Exception:
        pass
    page.wait_for_timeout(1200)
    # 点击后只读回查，不再次打开下拉或把失效点击视为切站成功。
    for _ in range(10):
        state = read_selector(False)
        if state.get('status') == 'already-set':
            return {"status": "changed", "site": marketplace.code, "label": str(state.get('current') or '')}
        page.wait_for_timeout(300)
    raise RuntimeError(f"卖家精灵切站后未确认目标站点 {marketplace.code}，当前值为 {state.get('current', '')}")


def _matches_amazon_postal_code(text: str, postal_code: str) -> bool:
    compact_text = re.sub(r"[^A-Z0-9]", "", unicodedata.normalize('NFKC', str(text or "")).upper())
    compact_postal = re.sub(r"[^A-Z0-9]", "", str(postal_code or "").upper())
    sector = re.sub(r"[A-Z]{2}$", "", compact_postal)
    needles = tuple(dict.fromkeys(value for value in (compact_postal, sector) if len(value) >= 4))
    return any(needle in compact_text for needle in needles)


def amazon_postal_code_matches(text: str, postal_code: str) -> bool:
    return _matches_amazon_postal_code(text, postal_code)


def amazon_location_text(page: Any) -> str:
    location = page.locator("#glow-ingress-line2, #nav-global-location-slot").first
    if not location.count():
        return ""
    try:
        return str(location.text_content(timeout=3000) or "").strip()
    except Exception:
        return ""


def _first_visible_locator(page: Any, selector: str, *, timeout: int = 300) -> Any | None:
    candidates = page.locator(selector)
    try:
        count = candidates.count()
    except Exception:
        return None
    for index in range(count):
        candidate = candidates.nth(index)
        try:
            if candidate.is_visible(timeout=timeout):
                return candidate
        except Exception:
            continue
    return None


def _locator_label(locator: Any) -> str:
    values: list[str] = []
    for getter, argument in (
        ("input_value", None),
        ("text_content", None),
        ("get_attribute", "aria-label"),
    ):
        try:
            method = getattr(locator, getter)
            value = method(timeout=500) if argument is None else method(argument, timeout=500)
        except Exception:
            continue
        if value:
            values.append(str(value))
    return " ".join(values).strip()


def _first_visible_locator_matching(
    page: Any,
    selector: str,
    pattern: re.Pattern[str],
) -> Any | None:
    candidates = page.locator(selector)
    try:
        count = candidates.count()
    except Exception:
        return None
    for index in range(count):
        candidate = candidates.nth(index)
        try:
            if candidate.is_visible(timeout=200) and pattern.search(_locator_label(candidate)):
                return candidate
        except Exception:
            continue
    return None


def _amazon_success_text(page: Any) -> str:
    candidates = page.locator(
        "#GLUXHiddenSuccessSelectedAddressPlaceholder, #GLUXZipConfirmationValue"
    )
    try:
        count = candidates.count()
    except Exception:
        return ""
    for index in range(count):
        try:
            text = str(candidates.nth(index).text_content(timeout=500) or "").strip()
        except Exception:
            continue
        if text:
            return text
    return ""


def _amazon_confirmation_button(page: Any) -> Any | None:
    confirmation = _first_visible_locator(
        page,
        "#GLUXConfirmClose, #GLUXConfirmClose-announce",
    )
    if confirmation is not None:
        return confirmation
    return _first_visible_locator(
        page,
        "button[name='glowDoneButton'], input[name='glowDoneButton']",
    )


def _amazon_visible_error(page: Any) -> str:
    candidates = page.locator(
        "#GLUXZipError, #GLUXZipUnavailable, #GLUXAddressSetError, "
        ".a-alert-inline-error, .glow-toaster-error"
    )
    try:
        count = candidates.count()
    except Exception:
        return ""
    for index in range(count):
        candidate = candidates.nth(index)
        try:
            if not candidate.is_visible(timeout=100):
                continue
            text = str(candidate.text_content(timeout=500) or "").strip()
            if text:
                return re.sub(r"\s+", " ", text)
        except Exception:
            continue
    return ""


def _wait_for_amazon_postal_state(
    page: Any,
    postal_code: str,
    *,
    timeout_ms: int,
) -> tuple[str, str]:
    deadline = time.monotonic() + timeout_ms / 1000
    while time.monotonic() < deadline:
        location_text = amazon_location_text(page)
        if _matches_amazon_postal_code(location_text, postal_code):
            return "header", location_text
        success_text = _amazon_success_text(page)
        if _matches_amazon_postal_code(success_text, postal_code):
            return "confirmation", success_text
        error_text = _amazon_visible_error(page)
        if error_text:
            return "error", error_text
        page.wait_for_timeout(250)
    return "timeout", amazon_location_text(page)


def ensure_amazon_postal_code(page: Any, postal_code: str) -> dict[str, str]:
    postal_code = str(postal_code or "").strip()
    if not postal_code:
        return {"status": "skipped", "text": ""}
    try:
        current_text = amazon_location_text(page)
        if _matches_amazon_postal_code(current_text, postal_code):
            return {"status": "already-set", "text": current_text}

        success_text = _amazon_success_text(page)
        if _matches_amazon_postal_code(success_text, postal_code):
            confirmation = _amazon_confirmation_button(page)
            if confirmation is not None:
                confirmation.click(timeout=5000)
                state, text = _wait_for_amazon_postal_state(page, postal_code, timeout_ms=12000)
                if state == "header":
                    return {"status": "success", "text": text}

        for selector in ("#sp-cc-accept", "#sp-cc-rejectall-link"):
            try:
                button = _first_visible_locator(page, selector, timeout=800)
                if button is not None:
                    button.click(timeout=3000)
                    page.wait_for_timeout(1000)
                    break
            except Exception:
                continue

        entry = None
        for selector in (
            "#nav-global-location-popover-link",
            "#glow-ingress-block",
            "#nav-global-location-slot",
        ):
            entry = _first_visible_locator(page, selector, timeout=1000)
            if entry is not None:
                break
        if entry is None:
            return {
                "status": "failed",
                "error": "Amazon location entry not found",
                "text": amazon_location_text(page),
            }
        entry.click(timeout=10000)
        page.wait_for_timeout(700)

        change = _first_visible_locator(page, "#GLUXChangePostalCodeLink", timeout=500)
        if change is None:
            change = _first_visible_locator_matching(
                page,
                "button, input[type='button'], input[type='submit'], .a-button-text, a",
                re.compile(
                    r"Change address|Change postal|Die Adresse ändern|Adresse ändern|"
                    r"Lieferadresse ändern|Modifier l'adresse|Changer l'adresse|更改地址|配送地址",
                    re.I,
                ),
            )
        if change is not None:
            change.click(timeout=5000)
            page.wait_for_timeout(700)

        split_first = _first_visible_locator(page, '#GLUXZipUpdateInput_0')
        split_second = _first_visible_locator(page, '#GLUXZipUpdateInput_1')
        postal_input = _first_visible_locator(
            page,
            "#GLUXZipUpdateInput, input[name='zipCode'], input[name='postalCode'], "
            "input[placeholder*='zip' i], input[placeholder*='postal' i], "
            "input[aria-label*='zip' i], input[aria-label*='postal' i], "
            "input[aria-label*='Postleitzahl' i]",
            timeout=1000,
        )
        if split_first is not None and split_second is not None:
            digits = re.sub(r'\D', '', postal_code)
            if len(digits) != 7:
                raise ValueError('日本站分段邮编需要7位数字')
            split_first.fill(digits[:3], timeout=10000)
            split_second.fill(digits[3:], timeout=10000)
        elif postal_input is None:
            return {
                "status": "failed",
                "error": "Amazon postal-code input not visible",
                "text": amazon_location_text(page),
            }
        else:
            postal_input.fill(postal_code, timeout=10000)
        page.wait_for_timeout(300)

        apply_button = _first_visible_locator(
            page,
            "#GLUXZipUpdate input.a-button-input, #GLUXZipUpdate button",
            timeout=500,
        )
        if apply_button is None:
            apply_button = _first_visible_locator_matching(
                page,
                "#GLUXZipUpdate, #GLUXZipUpdate-announce, "
                "[id^='a-popover-content-'] input[type='submit'], "
                "[id^='a-popover-content-'] button, "
                "[id^='a-popover-content-'] .a-button-input, "
                "[id^='a-popover-content-'] .a-button-text",
                re.compile(
                    r"^(Apply|Anwenden|Übernehmen|Speichern|Weiter|Appliquer|"
                    r"Valider|Enregistrer|適用|変更|Aplicar|Applica|Salvar|应用|确定|确认)$",
                    re.I,
                ),
            )
        if apply_button is None:
            return {
                "status": "failed",
                "error": "Amazon postal-code apply button not found",
                "text": amazon_location_text(page),
            }
        apply_button.click(timeout=10000)

        state, text = _wait_for_amazon_postal_state(page, postal_code, timeout_ms=15000)
        if state == "confirmation":
            confirmation = _amazon_confirmation_button(page)
            if confirmation is None:
                return {
                    "status": "failed",
                    "error": "Amazon postal-code confirmation button not visible",
                    "text": text,
                }
            confirmation.click(timeout=10000)
            state, text = _wait_for_amazon_postal_state(page, postal_code, timeout_ms=12000)
        elif state == "header":
            confirmation = _amazon_confirmation_button(page)
            if confirmation is not None:
                confirmation.click(timeout=5000)

        if state == "header":
            return {"status": "success", "text": text}
        if state == "error":
            return {"status": "failed", "error": text, "text": amazon_location_text(page)}
        result = {
            "status": "failed",
            "error": f"Amazon location text did not include target postal code {postal_code}",
            "text": text,
        }
        if result.get("status") == "failed" and "location text did not include" in str(result.get("error") or ""):
            # Amazon 有时已保存新地址，但顶部文字要刷新后才更新。
            try:
                page.reload(wait_until="domcontentloaded", timeout=30_000)
                page.wait_for_timeout(1200)
                location = page.locator("#glow-ingress-line2, #nav-global-location-slot").first
                text = str(location.text_content(timeout=3000) or "").strip()
                if _matches_amazon_postal_code(text, postal_code):
                    return {"status": "success", "text": text}
            except Exception:
                pass
        return result
    except Exception as exc:
        return {"status": "failed", "error": str(exc), "text": ""}


async def ensure_amazon_postal_code_async(page, postal_code):
    """在异步采集页设置本批邮编，兼容日本分段输入，成功必须回查顶部地址。"""
    async def visible(selector):
        candidates = page.locator(selector)
        for index in range(await candidates.count()):
            item = candidates.nth(index)
            if await item.is_visible():
                return item
        return None

    async def location():
        node = await visible('#glow-ingress-line2, #nav-global-location-slot')
        return str(await node.text_content() or '') if node is not None else ''

    try:
        text = await location()
        if amazon_postal_code_matches(text, postal_code):
            return {'status': 'already-set', 'text': text}
        cookie = await visible('#sp-cc-accept, #sp-cc-rejectall-link')
        if cookie is not None:
            await cookie.click(timeout=3000)
        entry = await visible('#nav-global-location-popover-link, #glow-ingress-block, #nav-global-location-slot')
        if entry is None:
            raise ValueError('没有找到配送地址入口')
        await entry.click(timeout=10000)
        await page.wait_for_timeout(700)
        change = await visible('#GLUXChangePostalCodeLink')
        if change is not None:
            await change.click(timeout=5000)
            await page.wait_for_timeout(700)
        first = await visible('#GLUXZipUpdateInput_0')
        second = await visible('#GLUXZipUpdateInput_1')
        if first is not None and second is not None:
            digits = re.sub(r'\D', '', postal_code)
            if len(digits) != 7:
                raise ValueError('日本站分段邮编需要7位数字')
            await first.fill(digits[:3], timeout=5000)
            await second.fill(digits[3:], timeout=5000)
        else:
            postal = await visible("#GLUXZipUpdateInput, input[name='zipCode'], input[name='postalCode']")
            if postal is None:
                raise ValueError('没有找到邮编输入框')
            await postal.fill(postal_code, timeout=5000)
        apply = await visible('#GLUXZipUpdate input.a-button-input, #GLUXZipUpdate button, #GLUXZipUpdate-announce')
        if apply is None:
            raise ValueError('没有找到邮编应用按钮')
        await apply.click(timeout=5000)
        for _ in range(48):
            await page.wait_for_timeout(250)
            confirm = await visible("#GLUXConfirmClose, #GLUXConfirmClose-announce, button[name='glowDoneButton'], input[name='glowDoneButton']")
            if confirm is not None:
                await confirm.click(timeout=5000)
            text = await location()
            if amazon_postal_code_matches(text, postal_code):
                return {'status': 'success', 'text': text}
        raise ValueError('设置后顶部配送邮编仍未匹配')
    except Exception as exc:
        return {'status': 'failed', 'error': str(exc), 'text': ''}
