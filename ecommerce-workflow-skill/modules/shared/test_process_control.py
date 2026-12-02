"""验证本次工作进程回收、浏览器保留和原始故障记录。"""
import os
from pathlib import Path
import subprocess
import sys
import tempfile
import time
import unittest
from unittest.mock import Mock, patch

import psutil

from shared.process_control import terminate_command_tree
from shared.test_research_workflow import ResearchWorkflowTests
from shared.research_workflow import new_run
from shared.subprocess_runner import run_command


class ProcessControlTests(unittest.TestCase):
    def test_runner_interrupt_stops_owned_process(self):
        with patch('shared.subprocess_runner._monitor_command', side_effect=KeyboardInterrupt), \
             patch('shared.subprocess_runner.monitor_event'):
            with self.assertRaises(KeyboardInterrupt):
                run_command('interrupt-fixture', [sys.executable, '-c', 'import time; time.sleep(10)'])

    @unittest.skipUnless(Path(r'C:\Program Files\Google\Chrome\Application\chrome.exe').exists(), '需要本机隔离Chrome')
    def test_real_browser_child_survives_worker_cleanup(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            pidfile = root/'browser.pid'
            command = [r'C:\Program Files\Google\Chrome\Application\chrome.exe', '--headless=new',
                       '--disable-background-networking', '--no-first-run', '--remote-debugging-port=0',
                       f'--user-data-dir={root / "profile"}', 'about:blank']
            code = ("import pathlib,subprocess,time; "
                    f"p=subprocess.Popen({command!r},stdout=subprocess.DEVNULL,stderr=subprocess.DEVNULL); "
                    f"pathlib.Path({str(pidfile)!r}).write_text(str(p.pid)); time.sleep(30)")
            worker = subprocess.Popen([sys.executable, '-c', code], creationflags=0x08000000)
            browser = None
            try:
                deadline = time.monotonic() + 5
                while not pidfile.exists() and time.monotonic() < deadline:
                    time.sleep(0.05)
                browser = psutil.Process(int(pidfile.read_text()))
                time.sleep(0.5)
                result = terminate_command_tree(worker)
                worker.wait(timeout=5)
                self.assertIn(browser.pid, result['preserved'])
                self.assertTrue(browser.is_running())
            finally:
                if worker.poll() is None:
                    terminate_command_tree(worker)
                    worker.wait(timeout=5)
                if browser is not None:
                    owned = browser.children(recursive=True) + [browser]
                    for item in owned:
                        try:
                            item.kill()
                        except psutil.NoSuchProcess:
                            pass
                    psutil.wait_procs(owned, timeout=5)

    def test_browser_branch_and_its_children_are_preserved(self):
        root, worker, browser, renderer = [Mock(pid=i) for i in (100, 101, 102, 103)]
        for item, name, parent in ((root, 'python.exe', 1), (worker, 'node.exe', 100),
                                   (browser, 'chrome.exe', 100), (renderer, 'utility.exe', 102)):
            item.name.return_value = name
            item.ppid.return_value = parent
            item.is_running.return_value = False
        root.children.return_value = [worker, browser, renderer]
        with patch('shared.process_control.psutil.Process', return_value=root), \
             patch('shared.process_control.psutil.wait_procs', return_value=([], [])):
            result = terminate_command_tree(Mock(pid=100))
        self.assertEqual(result['preserved'], [102, 103])
        root.kill.assert_called_once()
        worker.kill.assert_called_once()
        browser.suspend.assert_not_called()
        browser.kill.assert_not_called()
        renderer.kill.assert_not_called()


class WorkflowCleanupTests(unittest.TestCase):
    # 复用已有临时工作簿与配方工具，不重复收集原模块的测试。
    setUp = ResearchWorkflowTests.setUp
    recipe = ResearchWorkflowTests.recipe

    def test_interrupt_is_recorded_and_cleanup_runs(self):
        flow = new_run(self.source, self.directory, 'keywords')
        process = Mock(pid=999, returncode=-1)
        process.wait.side_effect = [KeyboardInterrupt(), -1]
        process.poll.return_value = None
        with patch('shared.research_workflow.subprocess.Popen', return_value=process), \
             patch('shared.research_workflow.terminate_command_tree', return_value={'terminated': [999]}) as cleanup:
            self.assertEqual(1, flow.drive(self.recipe()))
        cleanup.assert_called_once_with(process)
        record = flow.state['stages']['keyword_research']['attempts'][0]['commands'][0]
        self.assertEqual('KeyboardInterrupt', record['error_type'])

    def test_timeout_stops_child_but_unrelated_process_continues(self):
        child_marker, control_marker = self.root/'child.txt', self.root/'control.txt'
        child_code = f"import pathlib,time; time.sleep(2); pathlib.Path({str(child_marker)!r}).write_text('late')"
        control_code = f"import pathlib,time; time.sleep(2); pathlib.Path({str(control_marker)!r}).write_text('ok')"
        flags = subprocess.CREATE_NO_WINDOW if os.name == 'nt' else 0
        control = subprocess.Popen([sys.executable, '-c', control_code], creationflags=flags)
        parent = ("import subprocess,sys,time; "
                  f"subprocess.Popen([sys.executable,'-c',{child_code!r}],creationflags={flags}); time.sleep(10)")
        flow = new_run(self.source, self.directory, 'keywords')
        recipe = self.recipe(parent)
        recipe['stages']['keyword_research']['commands'][0]['timeout'] = 0.8
        try:
            self.assertEqual(1, flow.drive(recipe))
            control.wait(timeout=5)
            time.sleep(0.3)
            self.assertFalse(child_marker.exists())
            self.assertTrue(control_marker.exists())
            record = flow.state['stages']['keyword_research']['attempts'][0]['commands'][0]
            self.assertEqual('TimeoutError', record['error_type'])
            self.assertTrue(record['cleanup']['terminated'])
        finally:
            if control.poll() is None:
                control.kill()
                control.wait(timeout=5)

    def test_cleanup_failure_does_not_replace_original_timeout(self):
        flow = new_run(self.source, self.directory, 'keywords')
        recipe = self.recipe('import time; time.sleep(0.15)')
        recipe['stages']['keyword_research']['commands'][0]['timeout'] = 0.05
        with patch('shared.research_workflow.terminate_command_tree', side_effect=OSError('cleanup failed')):
            self.assertEqual(1, flow.drive(recipe))
        record = flow.state['stages']['keyword_research']['attempts'][0]['commands'][0]
        self.assertEqual('TimeoutError', record['error_type'])
        self.assertIn('cleanup failed', record['cleanup_error'])
        self.assertIn('超过', record['error'])


# 避免 unittest 再次收集导入的原测试类。
del ResearchWorkflowTests
