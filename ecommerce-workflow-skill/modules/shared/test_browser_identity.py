"""以虚拟进程与端点验证真实PowerShell门禁，不连接本机浏览器。"""
import ast
import json
import os
from pathlib import Path
import subprocess
import tempfile
import unittest


class BrowserIdentityTests(unittest.TestCase):
    def test_all_python_cdp_connections_have_identity_guard(self):
        root=Path(__file__).resolve().parents[2]
        count=0
        for directory in ('modules','scripts'):
            for path in (root/directory).rglob('*.py'):
                if path.name.startswith('test'):
                    continue
                for node in ast.walk(ast.parse(path.read_text(encoding='utf-8-sig'))):
                    if isinstance(node,ast.Call) and isinstance(node.func,ast.Attribute) and node.func.attr=='connect_over_cdp':
                        count+=1
                        self.assertIsInstance(node.args[0],ast.Call,str(path))
                        self.assertEqual('assert_project_browser',node.args[0].func.id,str(path))
        self.assertGreaterEqual(count,15)

    def test_all_javascript_connections_have_identity_guard(self):
        root=Path(__file__).resolve().parents[2]
        paths=[p for p in (root/'modules').rglob('*.mjs') if 'connectOverCDP(' in p.read_text(encoding='utf-8')]
        self.assertGreaterEqual(len(paths),6)
        for path in paths:
            text=path.read_text(encoding='utf-8')
            self.assertEqual(text.count('connectOverCDP('),text.count('connectOverCDP(assertProjectBrowser('),str(path))

    @unittest.skipUnless(os.name=='nt','PowerShell进程门禁仅适用于Windows项目环境')
    def test_real_guard_rejects_other_profile_executable_and_endpoint(self):
        guard=Path(__file__).resolve().parents[2]/'scripts/assert_project_browser.ps1'
        with tempfile.TemporaryDirectory() as directory:
            root=Path(directory)
            config=root/'browser.json'
            profile=str(root/'project-profile')
            exe=str(root/'chrome.exe')
            config.write_text(json.dumps({'port':19234,'profile_dir':profile,'browser_path':exe}),encoding='utf-8')
            # 用假的系统查询和HTTP响应驱动真实门禁，完全不读取用户进程或页面。
            template="""
function global:Get-NetTCPConnection { param($LocalPort,$State) [pscustomobject]@{OwningProcess=123} }
function global:Get-CimInstance { param($ClassName,$Filter) [pscustomobject]@{
 CommandLine='--user-data-dir="PROFILE" --remote-debugging-port=19234'
 ExecutablePath='EXE'
} }
function global:Invoke-RestMethod { param($Uri,$TimeoutSec) [pscustomobject]@{webSocketDebuggerUrl='ws://127.0.0.1:19234/devtools/browser/real'} }
& 'GUARD' -ConfigPath 'CONFIG' -Endpoint 'ENDPOINT'
exit $LASTEXITCODE
"""
            for label,process_profile,process_exe,endpoint,code in (
                ('http',profile,exe,'http://127.0.0.1:19234',0),
                ('ws',profile,exe,'ws://127.0.0.1:19234/devtools/browser/real',0),
                ('wrong-profile',str(root/'personal-profile'),exe,'http://127.0.0.1:19234',1),
                ('wrong-exe',profile,str(root/'other.exe'),'http://127.0.0.1:19234',1),
                ('wrong-port',profile,exe,'http://127.0.0.1:9223',1),
                ('remote',profile,exe,'http://example.com:19234',1),
                ('wrong-session',profile,exe,'ws://127.0.0.1:19234/devtools/browser/other',1),
            ):
                with self.subTest(case=label):
                    text=template
                    for key,value in {'PROFILE':process_profile,'EXE':process_exe,'GUARD':str(guard),
                                      'CONFIG':str(config),'ENDPOINT':endpoint}.items():
                        text=text.replace(key,value.replace("'","''"))
                    path=root/'probe.ps1'
                    path.write_text(text,encoding='utf-8-sig')
                    result=subprocess.run(['powershell.exe','-NoProfile','-NonInteractive','-File',str(path)],
                                          capture_output=True,timeout=20)
                    self.assertEqual(code,result.returncode,result.stderr.decode(errors='replace'))


if __name__=='__main__':
    unittest.main()
