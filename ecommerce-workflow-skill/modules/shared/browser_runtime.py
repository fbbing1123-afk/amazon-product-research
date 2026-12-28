"""读取启动器确认过的项目浏览器端口，统一各阶段的默认连接地址。"""
from __future__ import annotations

import json
from pathlib import Path
import subprocess
from urllib.parse import urlparse


CONFIG_PATH = Path(__file__).resolve().parents[2] / '.workflow-state/sellersprite/browser-config.json'


def get_browser_port() -> int:
    if not CONFIG_PATH.exists():
        raise ValueError('缺少项目浏览器配置，请先运行项目浏览器启动器')
    config = json.loads(CONFIG_PATH.read_text(encoding='utf-8-sig'))
    value = config.get('port')
    if value is None:
        address = config.get('cdp_url') or config.get('debugger_address')
        value = urlparse(address if '://' in address else 'http://' + address).port if address else None
    if isinstance(value, bool) or not str(value).isdigit() or not 1 <= int(value) <= 65535:
        raise ValueError(f'项目浏览器端口记录无效，请重新运行浏览器启动器：{CONFIG_PATH}')
    return int(value)


def get_debugger_address() -> str:
    return f'127.0.0.1:{get_browser_port()}'


def get_cdp_url() -> str:
    return f'http://{get_debugger_address()}'


def assert_project_browser(endpoint: str) -> str:
    """任何CDP连接前核验监听进程、浏览器程序和专用用户目录。"""
    guard = Path(__file__).resolve().parents[2] / 'scripts/assert_project_browser.ps1'
    try:
        result = subprocess.run(
            ['powershell.exe', '-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass',
             '-File', str(guard), '-ConfigPath', str(CONFIG_PATH), '-Endpoint', endpoint],
            capture_output=True, timeout=20, check=False)
    except (OSError, subprocess.TimeoutExpired) as error:
        raise RuntimeError('无法核验项目专用浏览器，连接已阻止，请重新运行项目启动器') from error
    if result.returncode != 0:
        raise RuntimeError('项目浏览器身份核验失败，连接已阻止，请重新运行项目启动器')
    return endpoint
