"""验证故障证据不含输入值、采集失败兼容，以及当前批次的日志索引。"""
import json
from pathlib import Path
import tempfile
import unittest
from unittest.mock import AsyncMock, Mock, patch

from PIL import Image
from playwright.sync_api import sync_playwright

from shared.failure_evidence import capture_failure, capture_failure_async
from shared.research_workflow import new_run
from shared.test_research_workflow import ResearchWorkflowTests


class EvidencePageTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.runtime = sync_playwright().start()
        cls.browser = cls.runtime.chromium.launch(channel='chrome', headless=True)

    @classmethod
    def tearDownClass(cls):
        cls.browser.close()
        cls.runtime.stop()

    def setUp(self):
        self.temporary = tempfile.TemporaryDirectory()
        self.addCleanup(self.temporary.cleanup)
        self.directory = Path(self.temporary.name)
        self.page = self.browser.new_page()
        self.addCleanup(self.page.close)

    def test_input_values_are_omitted_and_masked_in_screenshot(self):
        self.page.set_content('<h1>测试页</h1><input type="password" value="private-fixture-value"><button>关闭</button>')
        box = self.page.locator('input').bounding_box()
        target = capture_failure(self.page, self.directory, RuntimeError('private-fixture-value'),
                                 context={'stage': 'fixture', 'password': 'private-fixture-value'})
        text = Path(target).read_text(encoding='utf-8')
        self.assertNotIn('private-fixture-value', text)
        record = json.loads(text)
        with Image.open(record['screenshot']) as image:
            self.assertEqual((0, 0, 0), image.convert('RGB').getpixel((int(box['x']+5), int(box['y']+5))))

    def test_closed_page_still_produces_diagnostic_record(self):
        self.page.close()
        target = capture_failure(self.page, self.directory, TimeoutError('original'))
        record = json.loads(Path(target).read_text(encoding='utf-8'))
        self.assertEqual('TimeoutError', record['error_type'])
        self.assertTrue(record['unavailable'])

    def test_unwritable_destination_does_not_raise_over_business_error(self):
        destination = self.directory/'is-a-file'
        destination.write_text('fixture')
        self.assertIsNone(capture_failure(self.page, destination, ValueError('original')))


class AsyncEvidenceTests(unittest.IsolatedAsyncioTestCase):
    async def test_disconnected_async_page_still_preserves_error_type(self):
        with tempfile.TemporaryDirectory() as directory:
            page = Mock(url='https://example.com/path?secret=fixture#private')
            page.evaluate = AsyncMock(side_effect=RuntimeError('disconnected'))
            page.screenshot = AsyncMock(side_effect=RuntimeError('disconnected'))
            target = await capture_failure_async(page, directory, TimeoutError('original'))
            value = json.loads(Path(target).read_text(encoding='utf-8'))
            self.assertEqual('https://example.com/path', value['url'])
            self.assertEqual('TimeoutError', value['error_type'])
            self.assertEqual(2, len(value['unavailable']))


class TaskEvidenceTests(unittest.TestCase):
    setUp = ResearchWorkflowTests.setUp

    def test_task_indexes_only_current_attempt_and_uses_existing_log_paths(self):
        flow = new_run(self.source, self.directory, 'keywords')
        current, old = self.directory/'current', self.directory/'old'
        current.mkdir()
        old.mkdir()
        (current/'failure-evidence.json').write_text('{}')
        (old/'failure-evidence.json').write_text('{}')
        flow.state['stages']['keyword_research']['attempts'] = [
            {'directory': str(old), 'commands': []},
            {'directory': str(current), 'commands': [{'stdout': 'current.stdout', 'stderr': 'current.stderr'}]},
        ]
        task = flow.task('keyword_research', 'original')
        self.assertEqual('current.stderr', task['diagnostics']['stderr'])
        self.assertEqual([str((current/'failure-evidence.json').resolve())], task['diagnostics']['failure_evidence'])

    def test_old_attempt_without_diagnostics_and_index_failure_remain_compatible(self):
        flow = new_run(self.source, self.directory, 'keywords')
        flow.state['stages']['keyword_research']['attempts'] = [{'commands': []}]
        self.assertEqual([], flow.task('keyword_research', 'original')['diagnostics']['failure_evidence'])
        flow.state['stages']['keyword_research']['attempts'][0]['directory'] = str(self.directory)
        with patch.object(Path, 'rglob', side_effect=OSError('unavailable')):
            task = flow.task('keyword_research', 'original')
        self.assertEqual('original', task['reason'])
        self.assertEqual('OSError', task['diagnostics']['evidence_index_error'])


del ResearchWorkflowTests
