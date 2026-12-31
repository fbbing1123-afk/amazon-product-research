"""检查记录端口的兼容性、各阶段默认值以及切换后的连接目标。"""
import argparse
from contextlib import ExitStack
import json
from pathlib import Path
import runpy
import tempfile
import unittest
from unittest.mock import Mock, patch

from shared import browser_runtime


class BrowserRuntimeTests(unittest.TestCase):
    def setUp(self):
        self.temporary = tempfile.TemporaryDirectory()
        self.addCleanup(self.temporary.cleanup)
        self.config = Path(self.temporary.name) / 'browser-config.json'
        self.override = patch.object(browser_runtime, 'CONFIG_PATH', self.config)
        self.override.start()
        self.addCleanup(self.override.stop)

    def save(self, value):
        self.config.write_text(json.dumps(value), encoding='utf-8-sig')

    def test_old_config_and_new_endpoint(self):
        with self.assertRaises(ValueError):
            browser_runtime.get_browser_port()
        self.save({'profile_dir': 'existing-profile'})
        with self.assertRaises(ValueError):
            browser_runtime.get_browser_port()
        self.save({'port': 19231, 'profile_dir': 'existing-profile'})
        self.assertEqual(browser_runtime.get_cdp_url(), 'http://127.0.0.1:19231')
        self.assertEqual(browser_runtime.get_debugger_address(), '127.0.0.1:19231')
        self.save({'cdp_url': 'http://127.0.0.1:19232'})
        self.assertEqual(browser_runtime.get_browser_port(), 19232)
        for value in (True, 0, 65536, 'bad'):
            self.save({'port': value})
            with self.assertRaises(ValueError):
                browser_runtime.get_browser_port()

    def test_current_cli_defaults_share_recorded_port(self):
        self.save({'port': 19233})
        skill = Path(__file__).resolve().parents[2]
        scripts = {
            'scripts/run_workflow.py': {'keyword_backfill_debugger_address': '127.0.0.1:19233', 'keyword_trends_debug_port': 19233},
            'scripts/run_review_prefetch.py': {'cdp': 'http://127.0.0.1:19233', 'max_downloads': 2},
            'scripts/repair_keyword_amazon_results.py': {'port': 19233},
            'modules/competitor_analysis/collect_basic_facts.py': {'cdp': None},
            'modules/competitor_analysis/collect_product_images.py': {'cdp': 'http://127.0.0.1:19233'},
            'modules/review_research/download_sellersprite_reviews.py': {'cdp': None},
            'modules/product_research/scripts/capture_sellersprite_categories.py': {'cdp': 'http://127.0.0.1:19233'},
            'modules/product_research/scripts/capture_sellersprite_report_charts.py': {'cdp': 'http://127.0.0.1:19233'},
            'modules/keyword_trends/refresh_ppc_bids.py': {'debug_port': 19233},
            'modules/keyword_trends/excel-sellersprite-trends.py': {'debug_port': 19233},
        }

        class Parsed(Exception):
            pass

        for name, defaults in scripts.items():
            with self.subTest(script=name):
                def inspect(parser, *args, **kwargs):
                    for key, expected in defaults.items():
                        self.assertEqual(parser.get_default(key), expected, (name, key))
                    raise Parsed()
                with patch.object(argparse.ArgumentParser, 'parse_args', inspect), \
                     patch.dict('os.environ', {'ECOMMERCE_WORKFLOW_SKIP_VENV_REEXEC': '1'}), \
                     self.assertRaises(Parsed):
                    runpy.run_path(str(skill / name), run_name='__main__')

    def test_preflight_connects_to_selected_port(self):
        from competitor_analysis import preflight_browser as module
        self.save({'port': 19234})
        seller = Mock(url='https://www.sellersprite.com/v2/welcome')
        amazon = Mock(url='https://www.amazon.com/')
        browser = Mock(contexts=[Mock(pages=[seller, amazon])])
        runtime = Mock()
        runtime.chromium.connect_over_cdp.return_value = browser
        manager = Mock(__enter__=Mock(return_value=runtime), __exit__=Mock(return_value=False))
        with patch('playwright.sync_api.sync_playwright', return_value=manager), \
             patch.object(module, 'debugger_ready', return_value=True), \
             patch.object(module, 'assert_project_browser', side_effect=lambda endpoint: endpoint) as guard, \
             patch.object(module.subprocess, 'run') as launch, \
             patch.object(module, 'ensure_sellersprite_logged_in'), \
             patch.object(module, 'preflight_amazon'):
            result = module.run_preflight(debugger_address='127.0.0.1:9223', site='US', postal_code=None)
        launch.assert_called_once()
        guard.assert_called_once_with('http://127.0.0.1:19234')
        runtime.chromium.connect_over_cdp.assert_called_once_with('http://127.0.0.1:19234')
        self.assertEqual(result['debugger_address'], '127.0.0.1:19234')

    def test_basic_facts_resolves_recorded_endpoint_only_when_collecting(self):
        from competitor_analysis import collect_basic_facts as module
        self.save({'port': 19247})
        for explicit, expected in ((None, 'http://127.0.0.1:19247'), ('http://127.0.0.1:19248', 'http://127.0.0.1:19248')):
            with self.subTest(explicit=explicit):
                runtime = Mock()
                runtime.chromium.connect_over_cdp.side_effect = RuntimeError('在实际连接处停止隔离测试')
                starter = Mock()
                starter.start.return_value = runtime
                with patch('playwright.sync_api.sync_playwright', return_value=starter), \
                     patch.object(module, 'assert_project_browser', side_effect=lambda endpoint: endpoint) as guard:
                    with self.assertRaisesRegex(RuntimeError, '实际连接处停止'):
                        with module.PluginCollector(explicit) as collector:
                            collector('B012345678', ['price'])
                guard.assert_called_once_with(expected)
                runtime.chromium.connect_over_cdp.assert_called_once_with(expected, timeout=20_000)
                runtime.stop.assert_called_once()

    def test_identity_guard_rejects_failures_before_connect(self):
        import subprocess
        for result in (Mock(returncode=1), OSError('missing'), subprocess.TimeoutExpired('guard',20)):
            with self.subTest(result=type(result).__name__):
                with patch.object(browser_runtime.subprocess, 'run', **(
                        {'side_effect':result} if isinstance(result,Exception) else {'return_value':result})):
                    with self.assertRaises(RuntimeError):
                        browser_runtime.assert_project_browser('http://127.0.0.1:19234')
        with patch.object(browser_runtime.subprocess, 'run', return_value=Mock(returncode=0)) as run:
            endpoint='http://127.0.0.1:19234'
            self.assertEqual(endpoint,browser_runtime.assert_project_browser(endpoint))
            self.assertIn(str(self.config),run.call_args.args[0])

    def test_preflight_never_connects_when_identity_rejected(self):
        from competitor_analysis import preflight_browser as module
        self.save({'port':19234})
        runtime=Mock()
        manager=Mock(__enter__=Mock(return_value=runtime),__exit__=Mock(return_value=False))
        with patch('playwright.sync_api.sync_playwright',return_value=manager), \
             patch.object(module,'debugger_ready',return_value=True), \
             patch.object(module.subprocess,'run'), \
             patch.object(module,'assert_project_browser',side_effect=RuntimeError('wrong profile')):
            with self.assertRaisesRegex(RuntimeError,'wrong profile'):
                module.run_preflight(debugger_address='127.0.0.1:19234',site='US',postal_code=None)
        runtime.chromium.connect_over_cdp.assert_not_called()

    def test_imported_keyword_function_reads_changed_config_at_call_time(self):
        from keyword_trends import sellersprite_playwright_runner as runner
        temporary = Path(self.temporary.name)
        for explicit, expected in ((None, 19241), (19242, 19242)):
            self.save({'port': 19241})
            with ExitStack() as stack:
                runtime = Mock()
                manager = Mock(__enter__=Mock(return_value=runtime), __exit__=Mock(return_value=False))
                stack.enter_context(patch.object(runner, 'require_sync_playwright', return_value=Mock(return_value=manager)))
                connect = stack.enter_context(patch.object(runner, 'connect_cdp', return_value=(Mock(), Mock(), Mock())))
                for name in ('navigate_sellersprite_tool', 'sleep', 'ensure_sellersprite_site',
                             'complete_task_page', 'disconnect_browser'):
                    stack.enter_context(patch.object(runner, name))
                runner.run_sellersprite_workflow(temporary, [], 'test', temporary/'result.json', port=explicit)
                self.assertEqual(expected, connect.call_args.args[1])

    def test_review_function_resolves_config_and_preserves_explicit_address(self):
        from review_research import run as review
        temporary = Path(self.temporary.name)
        for explicit, expected in ((None, '127.0.0.1:19243'), ('127.0.0.1:19244', '127.0.0.1:19244')):
            self.save({'port': 19243})
            with patch.object(review, 'run_command') as command, patch.object(review, 'monitor_event'):
                review.run_review_research(source=temporary/'input.xlsx', name='test', output_dir=temporary,
                                           python_exe='python', asins=['B012345678'], debugger_address=explicit)
            argv = command.call_args.args[1]
            self.assertEqual(expected, argv[argv.index('--debugger-address') + 1])

    def test_category_function_reads_config_only_when_argument_omitted(self):
        from product_research import run as product
        temporary = Path(self.temporary.name)
        for explicit in (None, '127.0.0.1:19246'):
            with patch.object(product, 'get_debugger_address', return_value='127.0.0.1:19245') as address, \
                 patch.object(product, 'protect_workbook_images', side_effect=RuntimeError('stop before IO')):
                with self.assertRaisesRegex(RuntimeError, 'stop before IO'):
                    product.run_category_research(source=temporary/'source.xlsx', template=temporary/'template.xlsx',
                        name='test', output_dir=temporary, python_exe='python', node_exe='node',
                        category_overview_debugger_address=explicit)
            self.assertEqual(1 if explicit is None else 0, address.call_count)


if __name__ == '__main__':
    unittest.main()
