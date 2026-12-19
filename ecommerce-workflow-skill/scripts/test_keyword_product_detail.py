"""通过本地模拟商品页验证图片、详情归属和变体切换，不访问外网。"""
from io import BytesIO
import json
from pathlib import Path
import sys
import tempfile
import unittest

from PIL import Image
from playwright.sync_api import sync_playwright, Error

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "modules"))
from keyword_backfill.product_detail import collect_detail, verify_product


class DetailTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        runtime = sync_playwright().start()
        cls.addClassCleanup(runtime.stop)
        try:
            cls.browser = runtime.chromium.launch(channel="chrome", headless=True)
        except Error:
            cls.browser = runtime.chromium.launch(headless=True)
        cls.addClassCleanup(cls.browser.close)

    def setUp(self):
        self.asin = "B000000001"
        work = tempfile.TemporaryDirectory()
        self.addCleanup(work.cleanup)
        self.folder = Path(work.name)
        self.page = self.browser.new_page()
        self.addCleanup(self.page.close)
        self.html = """<div id="glow-ingress-line2">New York 10001</div>
            <input type="hidden" id="ASIN" value="B000000001">
            <h1 id="productTitle">Wood press</h1>
            <div id="twister"><span class="selection">Small</span></div>
            <ul id="feature-bullets"><li>Includes 2 plates</li></ul>
            <table id="productOverview_feature_div"><tr><td>Material</td><td>Oak</td></tr></table>
            <div id="corePrice_feature_div"><div class="a-price"><span class="a-offscreen">$18</span></div></div>
            <img id="landingImage" src="/red.png">
            <ul id="altImages"><li class="imageThumbnail"><img src="/blue.png" width="50"
              onmouseover="document.querySelector('#landingImage').src='/blue.png'"></li></ul>"""
        self.page.route("**/*", self.respond)

    def respond(self, route):
        if "/dp/" in route.request.url:
            route.fulfill(body=self.html, content_type="text/html")
        elif route.request.url.endswith(".png"):
            buffer = BytesIO()
            Image.new("RGB", (160, 120), Path(route.request.url).stem).save(buffer, "PNG")
            route.fulfill(body=buffer.getvalue(), content_type="image/png")
        else:
            route.abort()

    def test_detail_and_gallery(self):
        result = collect_detail(self.page, self.asin, "US", self.folder)
        data = json.loads(Path(result["detail"]).read_text(encoding="utf-8"))
        self.assertEqual(data["price"], ["$18"])
        self.assertEqual(data["bullets"], ["Includes 2 plates"])
        self.assertIn("Oak", data["specs"][0])
        self.assertEqual(data["variant"], ["Small"])
        colors = []
        for path in result["images"]:
            with Image.open(path) as photo:
                colors.append(photo.getpixel((40, 40))[:3])
        self.assertEqual(colors, [(255, 0, 0), (0, 0, 255)])
        with self.assertRaisesRegex(ValueError, "站点"):
            verify_product(self.page, self.asin, "DE")

    def test_variant_changed_during_inspection(self):
        self.html = self.html.replace('onmouseover="', 'onmouseover="document.querySelector(\'#ASIN\').value=\'B000000002\';')
        with self.assertRaisesRegex(ValueError, "变体"):
            collect_detail(self.page, self.asin, "US", self.folder)
        self.assertEqual(list(self.folder.iterdir()), [])


if __name__ == "__main__":
    unittest.main()
