"""登记本进程创建的任务标签，只在成果保存并确认完成后关闭。"""
from urllib.parse import urlparse
from weakref import WeakKeyDictionary

from shared.amazon_access import is_amazon_access_url


_TASK_PAGES = WeakKeyDictionary()


def track_task_page(page, stage):
    """仅在新建页面后登记；复用用户原有标签时不能把它登记为本次创建。"""
    if page not in _TASK_PAGES:
        _TASK_PAGES[page] = {'stage': stage, 'complete': False}
    return page


def complete_task_page(page):
    """调用方须先保存并校验成果，失败、登录或待下载状态不得标记完成。"""
    if page in _TASK_PAGES:
        _TASK_PAGES[page]['complete'] = True


def _closable(page):
    record = _TASK_PAGES.get(page)
    if not record or not record['complete']:
        return False
    if page.is_closed():
        _TASK_PAGES.pop(page, None)
        return False
    url = str(page.url or '')
    path = urlparse(url).path.lower()
    # 即使调用方误把旧状态标为完成，当前登录或验证页面仍须留下。
    blocked = is_amazon_access_url(url) or any(s in path for s in ('/user/login', '/signin', '/captcha'))
    if blocked:
        record['complete'] = False
    return not blocked


def close_completed_task_page(page):
    try:
        if not _closable(page):
            return False
        stage = _TASK_PAGES[page]['stage']
        page.close(run_before_unload=False)
        _TASK_PAGES.pop(page, None)
        print(f'[标签] 已关闭完成的任务页：{stage}', flush=True)
        return True
    except Exception:
        # 清理失败保留页面，不能覆盖已经保存的业务成果或原始异常。
        print('[标签] 任务页关闭未完成，保留页面供后续处理', flush=True)
        if page in _TASK_PAGES:
            _TASK_PAGES[page]['complete'] = False
        return False


async def close_completed_task_page_async(page):
    try:
        if not _closable(page):
            return False
        stage = _TASK_PAGES[page]['stage']
        await page.close(run_before_unload=False)
        _TASK_PAGES.pop(page, None)
        print(f'[标签] 已关闭完成的任务页：{stage}', flush=True)
        return True
    except Exception:
        print('[标签] 任务页关闭未完成，保留页面供后续处理', flush=True)
        if page in _TASK_PAGES:
            _TASK_PAGES[page]['complete'] = False
        return False


def close_completed_task_pages(pages=None):
    """只处理明确登记的本次任务页，不按域名扫描或关闭历史标签。"""
    return sum(close_completed_task_page(page) for page in list(_TASK_PAGES if pages is None else pages))
