"""隔离页面验证状态分类与普通弹窗恢复，不访问业务网站。"""
from contextlib import redirect_stdout
import io
import json
from pathlib import Path
import sys
import unittest
from unittest.mock import patch

from playwright.sync_api import sync_playwright
from keyword_trends import sellersprite_playwright_runner as runner
from competitor_analysis import preflight_browser
from shared.amazon_access import AmazonAccessRequired


class PageRecoveryTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.runtime = sync_playwright().start()
        cls.browser = cls.runtime.chromium.launch(channel='chrome', headless=True)

    @classmethod
    def tearDownClass(cls):
        cls.browser.close()
        cls.runtime.stop()

    def setUp(self):
        self.page = self.browser.new_page()
        self.addCleanup(self.page.close)
        self.html = ''
        self.page.route('**/*', lambda route: route.fulfill(content_type='text/html; charset=utf-8', body=self.html))

    def show(self, body, working=True):
        self.html = ('<input placeholder="输入关键词">' if working else '') + body
        self.page.goto('https://www.sellersprite.com/v3/keyword-miner/')

    def test_informational_verification_text_is_not_a_challenge(self):
        for text in ('使用说明：遇到验证码时可以联系管理员。', '安全验证教程', '会员已到期时的常见问题',
                     '使用说明：遇到“请完成安全验证”提示时可以联系管理员。'):
            with self.subTest(text=text):
                self.show(f'<p>{text}</p>')
                self.assertEqual('ready', runner.guard_manual_state(self.page, 'fixture')['reason'])

    def test_visible_controls_and_blocking_messages_still_pause(self):
        for html, working, reason in (
            ('<input name="captcha">', True, 'captcha'),
            ('<div role="dialog">请完成安全验证</div>', True, 'captcha'),
            ('<div style="position:fixed;inset:0;background:white">请完成安全验证后继续访问</div>', True, 'captcha'),
            ('<h1>安全验证</h1>', False, 'captcha'),
            ('<div role="alert">当前套餐不支持</div>', True, 'vip'),
            ('<div role="alert">访问过于频繁</div>', True, 'risk'),
        ):
            with self.subTest(html=html):
                self.show(html, working)
                with self.assertRaises(runner.ManualActionRequired) as raised:
                    runner.guard_manual_state(self.page, 'fixture')
                self.assertEqual(reason, raised.exception.reason)

    def test_notice_closes_without_refresh_and_preserves_query(self):
        self.show('<div role="dialog">系统通知<button onclick="this.parentElement.remove()">关闭</button></div>')
        self.page.locator('input').fill('test query')
        result = runner.safe_auto_handle_page_issue(self.page)
        self.assertEqual('close', result['action'])
        self.assertTrue(result['recovered'])
        self.assertEqual('test query', self.page.locator('input').input_value())

    def test_ineffective_close_is_not_reported_as_recovered(self):
        self.show('<div role="dialog">系统通知<button>关闭</button></div>')
        result = runner.safe_auto_handle_page_issue(self.page)
        self.assertFalse(result['recovered'])
        self.assertTrue(self.page.get_by_role('dialog').is_visible())

    def test_business_confirmation_is_left_for_codex(self):
        self.show('<div role="dialog">确认删除记录<button onclick="window.clicked=true">关闭</button></div>')
        result = runner.safe_auto_handle_page_issue(self.page)
        self.assertTrue(result['needs_codex'])
        self.assertFalse(result['recovered'])
        self.assertIsNone(self.page.evaluate('window.clicked'))

    def test_keyword_row_accepts_normalized_visible_text(self):
        self.show('<table><tbody><tr><td>ＳＱＵＩＳＨＹ&nbsp; storage\u200b  organizer</td><td>123</td></tr></tbody></table>')
        result = runner.wait_first_row_ready(self.page, 'squishy storage organizer', timeout_ms=1000)
        self.assertTrue(result['hasKeyword'])

    def test_keyword_query_uses_input_group_and_never_history(self):
        self.show('''<button onclick="window.historyClicked=true">查询历史</button>
            <div class="el-input-group"><input placeholder="输入关键词" />
            <div class="el-input-group__append"><button onclick="window.queryClicked=true">查询</button></div></div>''', working=False)
        with patch.object(runner, 'sleep'), patch.object(runner, 'wait_first_row_ready'):
            runner.search_keyword(self.page, 'book cutting board set')
        self.assertTrue(self.page.evaluate('window.queryClicked'))
        self.assertIsNone(self.page.evaluate('window.historyClicked'))

    def test_keyword_query_rejects_history_when_submit_missing(self):
        self.show('<button onclick="window.historyClicked=true">查询历史</button>')
        with patch.object(runner, 'sleep'), patch.object(runner, 'wait_first_row_ready'):
            with self.assertRaisesRegex(Exception, '立即查询'):
                runner.search_keyword(self.page, 'book cutting boards')
        self.assertIsNone(self.page.evaluate('window.historyClicked'))

    def test_visible_history_closes_past_hidden_trend_drawer(self):
        self.show('''<div id="search-anlysis-drawer-echarts-trends" style="display:none"></div>
            <div class="el-drawer__wrapper"><button class="el-drawer__close-btn"
            onclick="this.parentElement.style.display='none';window.historyClosed=true">关闭</button></div>''')
        with patch.object(runner, 'sleep'):
            self.assertEqual('clicked', runner.close_drawer_if_open(self.page))
        self.assertTrue(self.page.evaluate('window.historyClosed'))

    def test_refresh_grace_keeps_one_start_time_across_polls(self):
        page = unittest.mock.Mock()
        observed = []
        def evaluate(_script, values):
            observed.append(values['startedAt'])
            return {'ready': len(observed) == 3}
        page.evaluate.side_effect = evaluate
        with patch.object(runner, 'wait_loading_gone'), patch.object(runner, 'sleep'), \
             patch.object(runner.time, 'time', side_effect=[100,101,104,108]):
            self.assertTrue(runner.wait_first_row_ready(page, 'query')['ready'])
        self.assertEqual([100000,100000,100000], observed)

    def test_wrong_first_row_does_not_replace_exact_target(self):
        self.show('<table><tbody><tr><td>flower press</td><td>999</td></tr>'
                  '<tr><td>flower press kit</td><td>123</td></tr></tbody></table>')
        result = runner.wait_first_row_ready(self.page, 'flower press kit', timeout_ms=1000)
        self.assertIn('123', result['rowText'])
        self.assertNotIn('999', result['rowText'])

    def test_similar_keyword_cannot_pass_refresh_grace(self):
        self.show('<table><tbody><tr><td>flower press kits</td><td>123</td></tr></tbody></table>')
        with patch.object(runner.time, 'time', return_value=0), patch.object(runner, 'sleep'):
            with self.assertRaisesRegex(RuntimeError, '超时'):
                runner.wait_first_row_ready(self.page, 'flower press kit', timeout_ms=80)

    def test_duplicate_target_rows_are_rejected(self):
        self.show('<table><tbody><tr><td>flower press kit</td></tr>'
                  '<tr><td>flower press kit</td></tr></tbody></table>')
        with self.assertRaisesRegex(Exception, '不唯一'):
            runner.wait_first_row_ready(self.page, 'flower press kit', timeout_ms=1000)

    def show_split_table(self, header='月搜索量'):
        self.show(f'''<div class="el-table"><div class="el-table__header-wrapper">
            <table><thead><tr><th>关键词</th><th>月搜索趋势</th><th>{header}</th></tr></thead></table></div>
            <div class="el-table__body-wrapper"><table><tbody>
            <tr><td>flower press</td><td><button onclick="window.wrong=true">999</button></td>
                <td><button onclick="window.wrong=true">456</button></td></tr>
            <tr><td><span>ＦＬＯＷＥＲ&nbsp; press kit</span></td>
                <td><button onclick="window.wrong=true">888</button></td>
                <td><button onclick="document.getElementById('drawer').hidden=false;
                    document.getElementById('search-trends').__vue__={{chart:{{}}}};window.correct=true">123</button></td></tr>
            </tbody></table></div></div>
            <div id="drawer" hidden><div id="search-anlysis-drawer-echarts-trends">
                <div>关键词：flower press kit</div><div>搜索量趋势</div>
                <div id="search-trends" style="width:200px;height:100px"></div></div></div>''')

    def test_split_header_opens_target_monthly_volume_only(self):
        self.show_split_table()
        with patch.object(runner, 'sleep'):
            runner.open_first_row_monthly_drawer(self.page, 'flower press kit')
        self.assertTrue(self.page.evaluate('window.correct'))
        self.assertIsNone(self.page.evaluate('window.wrong'))

    def test_missing_monthly_column_cannot_click_arbitrary_number(self):
        self.show_split_table(header='周搜索量')
        with self.assertRaisesRegex(Exception, '月搜索量入口'):
            runner.open_first_row_monthly_drawer(self.page, 'flower press kit')
        self.assertIsNone(self.page.evaluate('window.correct'))
        self.assertIsNone(self.page.evaluate('window.wrong'))

    def test_drawer_for_similar_keyword_is_rejected(self):
        for title in ('关键词：flower press kits', '搜索量趋势'):
            self.show(f'<div id="search-anlysis-drawer-echarts-trends">{title}</div>')
            with self.assertRaisesRegex(RuntimeError, '不一致'):
                runner.verify_drawer_keyword(self.page, 'flower press kit')


class PreflightClassificationTests(unittest.TestCase):
    def test_errors_keep_original_type_and_exit_code(self):
        for error, needs_user in ((TimeoutError('loading'), False), (ConnectionError('CDP'), False),
                                  (ValueError('locator'), False), (AmazonAccessRequired('验证'), True),
                                  (runner.ManualActionRequired('登录', 'login'), True),
                                  (PermissionError('套餐'), True)):
            with self.subTest(error=error):
                output = io.StringIO()
                with patch.object(sys, 'argv', ['preflight']), \
                     patch.object(preflight_browser, 'run_preflight', side_effect=error), redirect_stdout(output):
                    self.assertEqual(2, preflight_browser.main())
                value = json.loads(output.getvalue())
                self.assertEqual(type(error).__name__, value['error_type'])
                self.assertEqual(needs_user, value['requires_user_action'])
                self.assertEqual('user' if needs_user else 'codex', value['recovery_owner'])
