"""只读采集当前失败页面的最小证据，采集失败不覆盖业务异常。"""
from __future__ import annotations

from datetime import datetime, timezone
import json
from pathlib import Path
from urllib.parse import urlsplit, urlunsplit
import uuid


PAGE_SUMMARY = r'''() => ({
  title: document.title,
  controls: [...document.querySelectorAll('button, [role="button"], label, h1, [role="dialog"]')]
    .filter(e => {const r=e.getBoundingClientRect(); const s=getComputedStyle(e);
      return r.width>0 && r.height>0 && s.visibility!=='hidden' && s.display!=='none';})
    .slice(0,30).map(e => ({tag:e.tagName, role:e.getAttribute('role'),
      name:(e.getAttribute('aria-label') || e.innerText || '').slice(0,120)}))
})'''


def _start(directory, error, context, screenshot_path):
    folder = Path(directory) / uuid.uuid4().hex
    folder.mkdir(parents=True, exist_ok=True)
    record = {'schema': 'failure-evidence.v1', 'time': datetime.now(timezone.utc).isoformat(),
              'error_type': type(error).__name__,
              'context': {key: str(value) for key, value in context.items()
                          if key in {'stage', 'asin', 'keyword', 'action', 'attempt', 'run_id'}},
              'unavailable': []}
    return folder/'failure-evidence.json', Path(screenshot_path) if screenshot_path else folder/'page.png', record


def _url(value):
    parsed = urlsplit(value)
    return urlunsplit((parsed.scheme, parsed.hostname or '', parsed.path, '', ''))


def _save(target, record):
    temporary = target.with_suffix('.tmp')
    temporary.write_text(json.dumps(record, ensure_ascii=False, indent=2), encoding='utf-8')
    temporary.replace(target)
    return str(target.resolve())


def capture_failure(page, directory, error, *, context=None, screenshot_path=None):
    """不读取输入值；截图遮蔽输入框，页面失联时仍保存可得的诊断。"""
    try:
        target, image, record = _start(directory, error, context or {}, screenshot_path)
        if page is None:
            record['unavailable'].append('page: unavailable')
        else:
            for name, collect in (
                ('url', lambda: _url(page.url)),
                ('page', lambda: page.evaluate(PAGE_SUMMARY)),
                ('screenshot', lambda: (page.screenshot(path=str(image), mask=[page.locator('input, textarea, [contenteditable]')],
                                                       mask_color='#000000', timeout=2500), str(image.resolve()))[1]),
            ):
                try:
                    record[name] = collect()
                except Exception as problem:
                    record['unavailable'].append(f'{name}: {type(problem).__name__}')
        return _save(target, record)
    except Exception:
        return None


async def capture_failure_async(page, directory, error, *, context=None):
    """异步下载入口复用同一证据格式，不切换页面或干预已有下载。"""
    try:
        target, image, record = _start(directory, error, context or {}, None)
        if page is None:
            record['unavailable'].append('page: unavailable')
        else:
            try:
                record['url'] = _url(page.url)
            except Exception as problem:
                record['unavailable'].append(f'url: {type(problem).__name__}')
            try:
                record['page'] = await page.evaluate(PAGE_SUMMARY)
            except Exception as problem:
                record['unavailable'].append(f'page: {type(problem).__name__}')
            try:
                await page.screenshot(path=str(image), mask=[page.locator('input, textarea, [contenteditable]')],
                                      mask_color='#000000', timeout=2500)
                record['screenshot'] = str(image.resolve())
            except Exception as problem:
                record['unavailable'].append(f'screenshot: {type(problem).__name__}')
        return _save(target, record)
    except Exception:
        return None
