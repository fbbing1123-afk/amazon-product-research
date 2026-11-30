"""在无Git、无Python/Node命令的新目录中验证首次领取模板及已有填写内容保护。"""
import hashlib
import json
import os
from pathlib import Path
import shutil
import subprocess
import tempfile
import unittest
from zipfile import ZipFile


SKILL = Path(__file__).resolve().parents[2]
REPO = SKILL.parent
POWERSHELL = Path(os.environ.get('SystemRoot', r'C:\Windows'))/'System32/WindowsPowerShell/v1.0/powershell.exe'


@unittest.skipUnless(os.name == 'nt', '首次领取入口使用Windows自带PowerShell')
class FirstUseTemplateTests(unittest.TestCase):
    def setUp(self):
        self.temporary = tempfile.TemporaryDirectory(prefix='first-use-template-')
        self.addCleanup(self.temporary.cleanup)
        self.root = Path(self.temporary.name)/'下载 后的项目'
        self.skill = self.root/'ecommerce-workflow-skill'
        scripts = self.skill/'scripts'
        scripts.mkdir(parents=True)
        for name in ('prepare_research_template.ps1', 'setup_first_run.ps1', 'runtime_environment.ps1'):
            shutil.copyfile(SKILL/'scripts'/name, scripts/name)
        self.source = self.skill/'assets/产品调研模板.xlsx'
        self.source.parent.mkdir()
        shutil.copyfile(SKILL/'assets/产品调研模板.xlsx', self.source)
        shutil.copyfile(REPO/'领取填写模板.cmd', self.root/'领取填写模板.cmd')
        self.source_bytes = self.source.read_bytes()
        self.output = Path(self.temporary.name)/'用户 填写目录'
        self.target = self.output/'产品调研-待填写.xlsx'
        self.environment = {**os.environ, 'PATH':''}

    def run_script(self, name='prepare_research_template.ps1', *arguments):
        return subprocess.run([str(POWERSHELL), '-NoProfile', '-ExecutionPolicy', 'Bypass',
                               '-File', str(self.skill/'scripts'/name), *map(str, arguments)],
                              cwd=self.root, env=self.environment, stdout=subprocess.PIPE,
                              stderr=subprocess.PIPE, timeout=30)

    def prepare(self):
        process = self.run_script('prepare_research_template.ps1', '-OutputDir', self.output, '-AsJson')
        self.assertEqual(process.returncode, 0, process.stderr.decode('utf-8', errors='replace'))
        return json.loads(process.stdout.decode('utf-8-sig'))

    def test_new_download_without_dependencies_receives_exact_template(self):
        result = self.prepare()
        self.assertEqual(result['status'], 'created')
        self.assertEqual(Path(result['template_path']), self.target)
        self.assertEqual(self.target.read_bytes(), self.source_bytes)
        self.assertEqual(self.source.read_bytes(), self.source_bytes)
        self.assertEqual(len(result['instructions']), 3)
        with ZipFile(self.target) as archive:
            self.assertIsNone(archive.testzip())
        state = json.loads((self.skill/'.workflow-state/first-use-template.json').read_text(encoding='utf-8-sig'))
        self.assertEqual(state['source_sha256'], hashlib.sha256(self.source_bytes).hexdigest())
        self.assertEqual(state['template_path'], str(self.target))

    def test_repeat_run_preserves_existing_filled_copy(self):
        self.prepare()
        # 即使现有文件正在编辑或不是母版原字节，也不能擅自覆盖或要求重新填写。
        user_content = b'user-filled-content-must-stay'
        self.target.write_bytes(user_content)
        result = self.prepare()
        self.assertEqual(result['status'], 'existing')
        self.assertEqual(self.target.read_bytes(), user_content)
        self.assertEqual(self.source.read_bytes(), self.source_bytes)

    def test_missing_source_reports_error_and_preserves_existing_copy(self):
        self.output.mkdir()
        self.target.write_bytes(b'existing user file')
        self.source.rename(self.source.with_suffix('.missing'))
        process = self.run_script('prepare_research_template.ps1', '-OutputDir', self.output, '-AsJson')
        self.assertNotEqual(process.returncode, 0)
        self.assertEqual(self.target.read_bytes(), b'existing user file')
        self.assertFalse((self.skill/'.workflow-state/first-use-template.json').exists())

    def test_destination_directory_is_not_replaced_by_file(self):
        self.target.mkdir(parents=True)
        process = self.run_script('prepare_research_template.ps1', '-OutputDir', self.output, '-AsJson')
        self.assertNotEqual(process.returncode, 0)
        self.assertTrue(self.target.is_dir())
        self.assertEqual(self.source.read_bytes(), self.source_bytes)

    def test_setup_gives_template_before_reporting_missing_node(self):
        process = self.run_script('setup_first_run.ps1', '-TemplateDir', self.output)
        self.assertNotEqual(process.returncode, 0)
        self.assertIn(b'Node', process.stdout + process.stderr)
        self.assertEqual(self.target.read_bytes(), self.source_bytes)
        self.assertTrue((self.skill/'.workflow-state/first-use-template.json').is_file())
        self.assertFalse((self.skill/'.workflow-state/runtime.json').exists())

    def test_root_launcher_works_after_project_is_moved(self):
        # Windows直接接收完整命令行，避免列表转义给批处理文件名额外加入反斜杠。
        command = f'"{os.environ.get("COMSPEC", str(Path(os.environ["SystemRoot"])/"System32/cmd.exe"))}" /d /c call ".\\领取填写模板.cmd" -OutputDir "..\\用户 填写目录"'
        process = subprocess.run(command,
                                 input=b'\r\n', cwd=self.root, env=self.environment,
                                 stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=30)
        self.assertEqual(process.returncode, 0, (process.stdout+process.stderr).decode('utf-8', errors='replace'))
        self.assertEqual(self.target.read_bytes(), self.source_bytes)


if __name__ == '__main__':
    unittest.main()
