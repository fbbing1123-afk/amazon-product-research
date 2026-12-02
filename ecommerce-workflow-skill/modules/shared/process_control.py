"""按本次命令的进程归属清理工作进程，保留浏览器及其下载现场。"""
from __future__ import annotations

import psutil


BROWSER_NAMES = {'chrome', 'chrome.exe', 'chromium', 'chromium.exe', 'msedge.exe',
                 'firefox', 'firefox.exe', 'webkit', 'safari', 'headless_shell', 'headless_shell.exe'}


def terminate_command_tree(process, *, timeout=3):
    """冻结工作进程后清理派生任务；浏览器及其后代不参与冻结或结束。"""
    result = {'terminated': [], 'preserved': [], 'remaining': [], 'errors': []}
    suspended, workers = {}, {}
    try:
        root = psutil.Process(process.pid)
        if root.name().lower() in BROWSER_NAMES:
            result['preserved'].append(root.pid)
            return result
        root.suspend()
        suspended[root.pid] = root
        # 根进程停止派生后，再冻结各层工作进程，补查冻结期间出现的子进程。
        for _ in range(4):
            descendants, parents, preserved = [], {}, set()
            for item in root.children(recursive=True):
                try:
                    parents[item.pid] = item.ppid()
                    if item.name().lower() in BROWSER_NAMES:
                        preserved.add(item.pid)
                    descendants.append(item)
                except psutil.NoSuchProcess:
                    continue
            changed = True
            while changed:
                additions = {pid for pid, parent in parents.items() if parent in preserved} - preserved
                changed = bool(additions)
                preserved.update(additions)
            result['preserved'] = sorted(preserved)
            added = False
            for item in descendants:
                if item.pid in preserved or item.pid in suspended:
                    continue
                try:
                    item.suspend()
                    suspended[item.pid] = item
                    workers[item.pid] = item
                    added = True
                except psutil.NoSuchProcess:
                    continue
                except psutil.Error as error:
                    result['errors'].append(f'{item.pid}: {type(error).__name__}')
            if not added:
                break
        workers = {root.pid: root, **workers}
        for item in reversed(list(workers.values())):
            try:
                item.kill()
                result['terminated'].append(item.pid)
            except psutil.NoSuchProcess:
                pass
            except psutil.Error as error:
                result['errors'].append(f'{item.pid}: {type(error).__name__}')
        _, alive = psutil.wait_procs(list(workers.values()), timeout=timeout)
        result['remaining'] = [item.pid for item in alive]
    except psutil.NoSuchProcess:
        pass
    except (psutil.Error, OSError) as error:
        result['errors'].append(f'{process.pid}: {type(error).__name__}')
    finally:
        # 清理失败不能把仍存活的工作进程永久冻结；由原错误和附加记录交回诊断。
        for item in suspended.values():
            try:
                if item.is_running():
                    item.resume()
            except psutil.Error:
                pass
    return result
