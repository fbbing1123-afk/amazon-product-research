"""用隔离Chrome模拟插件掉线，不访问平台、不使用真实账号或浏览器配置。"""
import asyncio
from pathlib import Path
from types import SimpleNamespace
import tempfile
import unittest
from unittest.mock import AsyncMock, Mock, patch

from shared.sellersprite_plugin_login import (
    PROBE, SellerspriteLoginRequired, ensure_sellersprite_plugin_login,
    ensure_sellersprite_plugin_login_async,
)


TARGET = 'https://www.amazon.com/dp/B012345678'
PANEL = '#seller-sprite-extension-quick-view-listing'


def fixture(mode='success', *, opened=False, saved=True):
    """模拟二维码默认页、延迟自动填充、账号提交及恢复后的原商品面板。"""
    html = '''<div id="glow-ingress-line2">New York 10001</div>
    <div id="seller-sprite-extension-quick-view-listing">
      ASIN: B012345678 <span id="notice">主人！插件需要登录才能使用哦~</span>
      <span id="entry" onclick="openLogin()">立即登录</span>
      <button id="export" onclick="exports++; openLogin();">评论下载</button>
    </div>
    <label><input type="checkbox" checked>翻译标题和内容</label>
    <button onclick="wrong++">立即登录</button>
    <div id="main-sellersprite-extension" style="display:none">
      <h3>卖家精灵用户登录</h3><span>微信登录</span>
      <span id="account" onclick="switchAccount()">账号登录</span>
      <p id="qr">二维码已过期 点击刷新</p>
      <section id="form" style="display:none">
        <input id="user" placeholder="账号"><input id="secret" type="password" placeholder="密码">
        <button id="submit" onclick="submitLogin()">立即登录</button>
      </section><div id="error" role="alert"></div>
    </div>
    <script>
    let submits=0, opens=0, switches=0, wrong=0, exports=0;
    const root=document.querySelector('#main-sellersprite-extension');
    function openLogin(){opens++;root.style.display='block';}
    function switchAccount(){switches++;document.querySelector('#qr').style.display='none';
      document.querySelector('#form').style.display='block';
      setTimeout(()=>{if(SAVED){document.querySelector('#user').value='fixture-user';
        document.querySelector('#secret').value='fixture-secret';}},80);}
    function submitLogin(){submits++;
      if(MODE==='reject'){document.querySelector('#error').innerText='账号或密码错误';return;}
      if(MODE==='hang')return;
      if(MODE==='redirect'){location.href='/dp/B087654321';return;}
      root.style.display='none';
      document.querySelector('#notice').innerText='近30天销量: 123';
      document.querySelector('#entry').style.display='none';
      if(window.fixtureDownloaded)window.fixtureDownloaded({exports,submits,wrong});
    }
    </script>'''.replace('SAVED', 'true' if saved else 'false').replace('MODE', repr(mode))
    if opened:
        html += '<script>openLogin();</script>'
    if mode == 'ready':
        html += '<script>document.querySelector("#notice").innerText="近30天销量: 123";document.querySelector("#entry").style.display="none";</script>'
    if mode == 'captcha':
        html += '<script>openLogin();document.querySelector("#error").innerText="请完成人机验证";</script>'
    return html


class PluginLoginTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        from playwright.sync_api import sync_playwright
        cls.runtime = sync_playwright().start()
        cls.browser = cls.runtime.chromium.launch(channel='chrome', headless=True)

    @classmethod
    def tearDownClass(cls):
        cls.browser.close()
        cls.runtime.stop()

    def setUp(self):
        self.context = self.browser.new_context()
        self.addCleanup(self.context.close)
        self.page = self.context.new_page()

    def load(self, mode='success', **kwargs):
        html = fixture(mode, **kwargs)
        self.context.route('**/*', lambda route: route.fulfill(content_type='text/html; charset=utf-8', body=html))
        self.page.goto(TARGET)

    def counts(self):
        return self.page.evaluate('({submits, opens, switches, wrong, exports})')

    def test_ready_page_needs_no_clicks(self):
        self.load('ready')
        self.assertEqual(ensure_sellersprite_plugin_login(self.page, PANEL)['status'], 'ready')
        self.assertEqual(self.counts(), dict(submits=0, opens=0, switches=0, wrong=0, exports=0))

    def test_expired_qr_uses_saved_account_once_and_keeps_target(self):
        self.load()
        logs = Mock()
        result = ensure_sellersprite_plugin_login(self.page, PANEL, log=logs)
        self.assertEqual(result, {'status': 'restored', 'submitted': True})
        self.assertEqual(self.counts(), dict(submits=1, opens=1, switches=1, wrong=0, exports=0))
        self.assertEqual(self.page.url, TARGET)
        self.assertNotIn('fixture-', repr(logs.call_args_list))
        probe = self.page.evaluate(PROBE, PANEL)
        self.assertTrue(all(type(value) is bool for key, value in probe.items() if key != 'entry'))
        self.assertNotIn('fixture-', repr(probe))

    def test_already_open_dialog_is_reused(self):
        self.load(opened=True)
        self.page.locator('#main-sellersprite-extension').evaluate('e=>e.style.height="0px"')
        ensure_sellersprite_plugin_login(self.page, PANEL)
        self.assertEqual(self.counts()['opens'], 1)
        self.assertEqual(self.counts()['submits'], 1)

    def test_web_account_sync_without_password_form(self):
        self.load(saved=False)
        self.page.evaluate('''() => {
          const button=document.createElement('button');button.id='web-sync';
          button.innerText='同步网页端账号';button.style.display='none';button.onclick=submitLogin;
          root.append(button);
          window.switchAccount=()=>{switches++;document.querySelector('#qr').style.display='none';
            button.style.display='block';};
          const foreign=document.createElement('button');foreign.innerText='同步网页端账号';
          foreign.onclick=()=>wrong++;document.body.append(foreign);
        }''')
        logs=Mock()
        result=ensure_sellersprite_plugin_login(self.page,PANEL,log=logs)
        self.assertEqual(result,{'status':'restored','submitted':True})
        self.assertEqual(self.counts(),dict(submits=1,opens=1,switches=1,wrong=0,exports=0))
        self.assertEqual(self.page.locator('#secret').input_value(),'')
        self.assertTrue(any(call.args[0]=='plugin_login_sync' for call in logs.call_args_list))

    def test_web_account_sync_timeout_does_not_repeat_submission(self):
        self.load('hang',saved=False)
        self.page.evaluate('''() => {
          const button=document.createElement('button');button.innerText='同步网页端账号';
          button.onclick=submitLogin;root.append(button);
        }''')
        with self.assertRaisesRegex(SellerspriteLoginRequired,'超时'):
            ensure_sellersprite_plugin_login(self.page,PANEL,timeout=0.8)
        self.assertEqual(self.counts()['submits'],1)

    def test_category_panel_uses_same_recovery(self):
        html = fixture().replace('seller-sprite-extension-quick-view-listing', 'seller-sprite-best-sellers-box')
        self.context.route('**/*', lambda route: route.fulfill(content_type='text/html; charset=utf-8', body=html))
        self.page.goto('https://www.amazon.com/gp/bestsellers/123')
        self.assertEqual(ensure_sellersprite_plugin_login(self.page, '#seller-sprite-best-sellers-box')['status'], 'restored')
        self.assertEqual(self.counts()['submits'], 1)

    def test_masked_side_panel_detects_login_notice_in_top_panel(self):
        self.load()
        self.page.evaluate('''() => {
          const top=document.createElement('div');top.id='seller-sprite-extension-quick-view-listing-page';
          top.append(document.querySelector('#notice'),document.querySelector('#entry'));
          document.body.append(top);
          const second=document.createElement('div');second.id='seller-sprite-extension-main-relation';
          second.innerHTML='<span id="other-notice">插件需要登录</span><span onclick="wrong++">立即登录</span>';
          document.body.append(second);
          const submit=window.submitLogin;
          window.submitLogin=()=>{submit();document.querySelector('#other-notice').innerText='流量词数据';};
        }''')
        self.assertEqual(ensure_sellersprite_plugin_login(self.page, PANEL)['status'], 'restored')
        self.assertEqual(self.counts(), dict(submits=1, opens=1, switches=1, wrong=0, exports=0))

    def test_other_site_cannot_receive_plugin_login(self):
        self.load()
        self.page.goto('https://example.com/')
        with self.assertRaises(SellerspriteLoginRequired):
            ensure_sellersprite_plugin_login(self.page, PANEL)
        self.assertEqual(self.counts()['submits'], 0)

    def test_missing_saved_credentials_preserves_page_without_submit(self):
        self.load(saved=False)
        with self.assertRaisesRegex(SellerspriteLoginRequired, '未自动填入'):
            ensure_sellersprite_plugin_login(self.page, PANEL, timeout=0.7)
        self.assertEqual(self.counts()['submits'], 0)
        self.assertFalse(self.page.is_closed())

    def test_rejected_password_is_not_resubmitted(self):
        self.load('reject')
        with self.assertRaisesRegex(SellerspriteLoginRequired, '拒绝保存'):
            ensure_sellersprite_plugin_login(self.page, PANEL)
        self.assertEqual(self.counts()['submits'], 1)

    def test_human_verification_is_not_clicked(self):
        self.load('captcha')
        with self.assertRaisesRegex(SellerspriteLoginRequired, '人工验证'):
            ensure_sellersprite_plugin_login(self.page, PANEL)
        self.assertEqual(self.counts()['submits'], 0)
        self.assertEqual(self.counts()['switches'], 0)

    def test_timeout_does_not_repeat_submit(self):
        self.load('hang')
        # 此用例验证提交后不重发，先完成夹具填充，避免机器繁忙时测成填充超时。
        self.page.evaluate('openLogin();switchAccount()')
        self.page.wait_for_function("!!document.querySelector('#secret').value")
        with self.assertRaisesRegex(SellerspriteLoginRequired, '超时'):
            ensure_sellersprite_plugin_login(self.page, PANEL, timeout=2)
        self.assertEqual(self.counts()['submits'], 1)

    def test_wrong_product_after_login_is_not_read_or_reentered(self):
        self.load('redirect')
        with self.assertRaisesRegex(SellerspriteLoginRequired, '原目标'):
            ensure_sellersprite_plugin_login(self.page, PANEL)
        self.assertTrue(self.page.url.endswith('/dp/B087654321'))


class AsyncPluginLoginTests(unittest.IsolatedAsyncioTestCase):
    async def asyncSetUp(self):
        from playwright.async_api import async_playwright
        self.runtime = await async_playwright().start()
        self.browser = await self.runtime.chromium.launch(channel='chrome', headless=True)
        self.context = await self.browser.new_context()
        self.page = await self.context.new_page()

    async def asyncTearDown(self):
        await self.browser.close()
        await self.runtime.stop()

    async def load(self, mode='success', **kwargs):
        async def route(request):
            await request.fulfill(content_type='text/html; charset=utf-8', body=fixture(mode, **kwargs))
        await self.context.route('**/*', route)
        await self.page.goto(TARGET)

    async def test_async_qr_recovery_and_rejection(self):
        for mode in ('success', 'reject'):
            await self.load(mode)
            if mode == 'success':
                self.assertEqual((await ensure_sellersprite_plugin_login_async(self.page, PANEL))['status'], 'restored')
            else:
                with self.assertRaises(SellerspriteLoginRequired):
                    await ensure_sellersprite_plugin_login_async(self.page, PANEL)
            self.assertEqual(await self.page.evaluate('submits'), 1)
            await self.context.unroute('**/*')

    async def test_export_in_progress_restores_login_without_second_download(self):
        from review_research.prefetch_sellersprite_reviews import prefetch_one
        await self.load('ready')
        tracker = SimpleNamespace(state='inProgress', error=None, started=False, last_progress_at=None, guid=None,
                                  completed_path=lambda: Path('fixture.xlsx'))
        completed = []
        def finish(counts):
            completed.append(counts)
            tracker.state = 'completed'
        await self.page.expose_function('fixtureDownloaded', finish)
        # 点击原导出后模拟账号被挤下线，恢复成功才让原下载完成。
        await self.page.locator('#export').evaluate('e=>e.onclick=()=>{exports++;document.querySelector("#notice").innerText="插件需要登录";openLogin();}')
        router = Mock(register=AsyncMock(return_value=tracker))
        log = Mock()
        with tempfile.TemporaryDirectory() as folder, patch(
                'review_research.prefetch_sellersprite_reviews.save_export',
                AsyncMock(return_value={'status':'downloaded','review_count':1})):
            result = await prefetch_one(self.context, router, 'B012345678', Path(folder), asyncio.Lock(),
                                        asyncio.Event(), asyncio.Event(), log, timeout=15, page=self.page, page_owned=True)
        self.assertEqual(result['status'], 'downloaded', result)
        self.assertTrue(self.page.is_closed())
        self.assertEqual(completed, [{'exports':1, 'submits':1, 'wrong':0}])
        self.assertEqual(sum(c.args[0] == 'review_started' for c in log.call_args_list), 1)
        self.assertEqual(sum(c.args[0] == 'plugin_login_submit' for c in log.call_args_list), 1)
        router.register.assert_awaited_once()

    async def test_rejected_login_during_export_pauses_remaining_products(self):
        from review_research.prefetch_sellersprite_reviews import prefetch_one
        await self.load('reject')
        await self.page.locator('#notice').evaluate('e=>e.innerText="近30天销量: 123"')
        await self.page.locator('#export').evaluate('e=>e.onclick=()=>{exports++;document.querySelector("#notice").innerText="插件需要登录";openLogin();}')
        tracker = SimpleNamespace(state='inProgress', error=None, started=False, last_progress_at=None, guid=None)
        router = Mock(register=AsyncMock(return_value=tracker))
        blocked = asyncio.Event()
        with tempfile.TemporaryDirectory() as folder:
            args = (self.context, router, 'B012345678', Path(folder), asyncio.Lock(),
                    asyncio.Event(), blocked, Mock())
            result = await prefetch_one(*args, timeout=10, page=self.page)
            following = await prefetch_one(*args, timeout=10)
        self.assertEqual(result['status'], 'needs_user_action', result)
        self.assertEqual(following['status'], 'not_attempted')
        self.assertTrue(blocked.is_set())
        self.assertFalse(self.page.is_closed())
        self.assertEqual(len(self.context.pages), 1)
        self.assertEqual(await self.page.evaluate('({exports,submits})'), {'exports':1, 'submits':1})


if __name__ == '__main__':
    unittest.main()
