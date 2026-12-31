"""使用隔离的无登录态Chrome验证本地邮编和切站表单，完全禁止网络请求。"""
import asyncio
import json
import os
import unittest

from shared.marketplaces import MARKETPLACES, ensure_amazon_postal_code, ensure_amazon_postal_code_async, ensure_sellersprite_site


def postal_fixture(site):
    """模拟稳定节点和真实输入交互，避免依靠模拟函数返回成功。"""
    inputs = '<input id="GLUXZipUpdateInput_0"><input id="GLUXZipUpdateInput_1">' if site == 'JP' else '<input id="GLUXZipUpdateInput">'
    return '''<div id="glow-ingress-line2">未设置</div>
        <button id="nav-global-location-popover-link" onclick="document.getElementById('form').hidden=false">配送地址</button>
        <div id="form" hidden>''' + inputs + '''<div id="GLUXZipUpdate"><button onclick="
        document.getElementById('glow-ingress-line2').textContent = [...document.querySelectorAll('input')].map(e=>e.value).join('-');
        document.getElementById('form').hidden = true;">適用</button></div></div>'''


def marketplace_fixture(site, *, working=True):
    """故意保留目标国旗和旧站点文字，验证文字优先且点击后确实回读。"""
    current = '日本站' if site == 'US' else '美国站'
    labels = json.dumps([m.seller_sprite_labels[0] for m in MARKETPLACES.values()], ensure_ascii=False)
    update = "document.querySelector('.market-select input').value = label;" if working else ''
    return f'''<div class="market-select el-select" onclick="document.getElementById('options').hidden=false">
        <input class="el-input__inner" readonly value="{current}">
        <svg width="1" height="1"><use xlink:href="#icon-{site}"></use></svg></div>
        <input placeholder="ASIN"><ul id="options" hidden></ul>
        <script>for (const label of {labels}) {{
            const item = document.createElement('li');
            item.role = 'option'; item.textContent = label;
            item.onclick = () => {{ {update} document.getElementById('options').hidden = true; }};
            document.getElementById('options').append(item);
        }}</script>'''


@unittest.skipUnless(os.environ.get('MULTISITE_BROWSER_TESTS') == '1', '仅显式启用隔离本地页面测试时启动Chrome')
class MultisitePostalBrowserTests(unittest.TestCase):
    def test_marketplace_selection_for_every_site_with_stale_icon(self):
        from playwright.sync_api import sync_playwright
        with sync_playwright() as runtime:
            browser = runtime.chromium.launch(channel='chrome', headless=True)
            try:
                context = browser.new_context(offline=True)
                page = context.new_page()
                for site, marketplace in MARKETPLACES.items():
                    with self.subTest(site=site):
                        page.set_content(marketplace_fixture(site))
                        result = ensure_sellersprite_site(page, site)
                        self.assertEqual(result['status'], 'changed')
                        self.assertEqual(page.locator('.market-select input').input_value(), marketplace.seller_sprite_labels[0])
                        self.assertEqual(ensure_sellersprite_site(page, site)['status'], 'already-set')
            finally:
                browser.close()

    def test_marketplace_failed_click_is_not_success(self):
        from playwright.sync_api import sync_playwright
        with sync_playwright() as runtime:
            browser = runtime.chromium.launch(channel='chrome', headless=True)
            try:
                context = browser.new_context(offline=True)
                page = context.new_page()
                page.set_content(marketplace_fixture('JP', working=False))
                with self.assertRaisesRegex(RuntimeError, '未确认目标站点 JP'):
                    ensure_sellersprite_site(page, 'JP')
                self.assertEqual(page.locator('.market-select input').input_value(), '美国站')
            finally:
                browser.close()

    def test_sync_postal_forms_for_all_sites(self):
        from playwright.sync_api import sync_playwright
        with sync_playwright() as runtime:
            browser = runtime.chromium.launch(channel='chrome', headless=True)
            try:
                context = browser.new_context(offline=True)
                page = context.new_page()
                for site, marketplace in MARKETPLACES.items():
                    with self.subTest(site=site):
                        page.set_content(postal_fixture(site))
                        result = ensure_amazon_postal_code(page, marketplace.postal_code)
                        self.assertEqual(result['status'], 'success', result)
                        if site == 'JP':
                            self.assertEqual(page.locator('#GLUXZipUpdateInput_0').input_value(), '100')
                            self.assertEqual(page.locator('#GLUXZipUpdateInput_1').input_value(), '0001')
            finally:
                browser.close()

    def test_async_postal_forms_for_all_sites(self):
        asyncio.run(self.async_forms())

    async def async_forms(self):
        from playwright.async_api import async_playwright
        async with async_playwright() as runtime:
            browser = await runtime.chromium.launch(channel='chrome', headless=True)
            try:
                context = await browser.new_context(offline=True)
                page = await context.new_page()
                for site, marketplace in MARKETPLACES.items():
                    with self.subTest(site=site):
                        await page.set_content(postal_fixture(site))
                        result = await ensure_amazon_postal_code_async(page, marketplace.postal_code)
                        self.assertEqual(result['status'], 'success', result)
            finally:
                await browser.close()


if __name__ == '__main__':
    unittest.main()
