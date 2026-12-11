"""在原商品或类目页恢复卖家精灵插件登录，只提交浏览器已填好的凭据。"""
from __future__ import annotations

import math
import re
import time

from shared.amazon_access import AmazonAccessRequired, is_amazon_access_url
from shared.amazon_checkpoint import same_amazon_target
from shared.marketplaces import url_belongs_to_amazon


LOGIN_ROOT = '#main-sellersprite-extension'
LOGIN_PROMPT = re.compile(r'需要登录(?!\s*(?:亚马逊|Amazon))|请先登录(?!\s*(?:亚马逊|Amazon))|未登录', re.I)


class SellerspriteLoginRequired(AmazonAccessRequired):
    """插件无法自动恢复，沿用业务的保留页面和暂停后续任务机制。"""


PROBE = r'''selector => {
  const visible = e => {
    const r = e.getBoundingClientRect(), s = getComputedStyle(e);
    return r.width > 0 && r.height > 0 && s.display !== 'none'
      && s.visibility !== 'hidden' && s.opacity !== '0';
  };
  const root = document.querySelector('#main-sellersprite-extension');
  const panel = document.querySelector(selector);
  // 浮层可能定位在零高度宿主之外，按可见标题判断，不能只看宿主矩形。
  const text = root ? root.innerText : '';
  // 详情侧栏可能仅显示星号；真正登录提示在顶部概览或主要流量词区域。
  const areas = [...new Set([selector, '#seller-sprite-extension-quick-view-listing-page',
    '#seller-sprite-extension-main-relation'])].map(scope => [scope, document.querySelector(scope)]);
  const expired = areas.filter(([, e]) => e && visible(e) && /需要登录(?!\s*(?:亚马逊|Amazon))|请先登录(?!\s*(?:亚马逊|Amazon))|未登录/i.test(e.innerText));
  const entry = expired.find(([, e]) => [...e.querySelectorAll('*')]
    .some(child => visible(child) && child.innerText?.trim() === '立即登录'));
  const dialog = !!root && [...root.querySelectorAll('*')]
    .some(e => visible(e) && e.innerText?.trim() === '卖家精灵用户登录');
  const inputs = root ? [...root.querySelectorAll('input')].filter(visible) : [];
  const password = inputs.find(e => e.type === 'password');
  const account = inputs.find(e => ['text', 'email', 'tel'].includes(e.type)
    && !/验证码/.test(e.placeholder || ''));
  const alerts = [...document.querySelectorAll('[role="alert"], .el-message')]
    .filter(visible).map(e => e.innerText).join(' ');
  const challenge = [...document.querySelectorAll(
    '#captchacharacters, #continueCheck, iframe[src*="recaptcha" i], iframe[src*="hcaptcha" i]'
  )].some(visible) || (dialog && (inputs.some(e => /验证码/.test(e.placeholder || ''))
    || /请完成.{0,8}验证|请拖动|滑动.{0,8}验证|人机验证/.test(text + alerts)));
  // 只返回是否填充，不把账号、密码、Cookie或表单内容传出浏览器。
  return {panel: !!panel && visible(panel), dialog,
    required: expired.length > 0, entry: entry ? entry[0] : selector, challenge,
    sync_available: !!root && [...root.querySelectorAll('button')]
      .some(e => visible(e) && !e.disabled && /同步网页端账号/.test(e.innerText)),
    filled: !!password && password.value.length > 0 && !!account && account.value.trim().length > 0,
    rejected: dialog && /账号或密码错误|用户名或密码错误|密码不正确|密码错误|账号不存在|登录失败|账户.{0,3}冻结|账号.{0,3}禁用/.test(text + alerts)};
}'''


def _target(page, expected_url):
    """恢复登录不导航、不处理其它站点，也不掩盖商品被切换或Amazon验证。"""
    if (page.is_closed() or is_amazon_access_url(page.url)
            or not url_belongs_to_amazon(page.url) or not same_amazon_target(page.url, expected_url)):
        raise SellerspriteLoginRequired('插件登录期间原目标发生变化或遇到Amazon验证，页面及进度保留')


def _actions(timeout):
    """同步与异步共用有限状态流程，每次恢复最多打开一次、切换一次、提交一次。"""
    if not math.isfinite(timeout) or timeout <= 0:
        raise ValueError('自动登录超时必须为有限正数')
    deadline = time.monotonic() + timeout
    opened = switched = submitted = activated = False
    state = yield 'probe'
    while True:
        if state['challenge']:
            raise SellerspriteLoginRequired('卖家精灵登录需要验证码或人工验证，页面及进度保留')
        if state['rejected']:
            raise SellerspriteLoginRequired('卖家精灵拒绝保存的账号密码，请在当前页面处理后定点继续')
        if state['panel'] and not state['dialog'] and not state['required']:
            return {'status': 'restored' if activated else 'ready', 'submitted': submitted}
        if time.monotonic() >= deadline:
            if switched and not submitted:
                raise SellerspriteLoginRequired('浏览器未自动填入完整账号密码，请在当前页面登录后定点继续')
            raise SellerspriteLoginRequired('卖家精灵自动重新登录超时，页面及进度保留；未重复提交')
        if (state['required'] or state['dialog']) and not activated:
            yield 'activate'
            activated = True
        if state['dialog'] and not switched:
            yield 'account'
            switched = True
        elif state['dialog'] and switched and (state['filled'] or state.get('sync_available')) and not submitted:
            # 标记后只点击一次，服务器拒绝或加载超时都不能重复发送登录请求。
            submitted = True
            yield 'submit' if state['filled'] else 'sync'
        elif state['required'] and not state['dialog'] and not opened:
            yield ('open', state['entry'])
            opened = True
        else:
            yield 'wait'
        state = yield 'probe'


def _emit(log, action):
    messages = {'open': '打开插件登录', 'account': '切换账号登录', 'sync': '同步网页端已登录账号',
                'submit': '提交浏览器已填充的登录表单', 'restored': '插件登录已恢复'}
    if action not in messages:
        return
    if log:
        log('plugin_login_' + action)
    else:
        print('[卖家精灵] ' + messages[action], flush=True)


def _control(page, panel_selector, action):
    """提交按钮限定在插件登录容器，避免误点背景中的其它立即登录入口。"""
    if action == 'open':
        return page.locator(panel_selector).get_by_text('立即登录', exact=True)
    root = page.locator(LOGIN_ROOT)
    if action == 'account':
        return root.get_by_text('账号登录', exact=True)
    if action == 'sync':
        return root.get_by_text('同步网页端账号', exact=True)
    return root.get_by_role('button', name='立即登录', exact=True)


def sellersprite_plugin_login_required(page, panel_selector):
    """下载等待期间只探测插件界面，实际恢复仍由调用方在原操作锁内执行。"""
    state = page.evaluate(PROBE, panel_selector)
    return state['dialog'] or state['required']


async def sellersprite_plugin_login_required_async(page, panel_selector):
    state = await page.evaluate(PROBE, panel_selector)
    return state['dialog'] or state['required']


def ensure_sellersprite_plugin_login(page, panel_selector, *, expected_url=None, log=None, timeout=20):
    """由同步业务在操作原页面时调用，不回传、重填或保存凭据。"""
    expected_url = expected_url or page.url
    flow = _actions(timeout)
    value = None
    try:
        while True:
            action = flow.send(value)
            value = None
            selector = panel_selector
            if isinstance(action, tuple):
                action, selector = action
            _target(page, expected_url)
            if action == 'probe':
                value = page.evaluate(PROBE, panel_selector)
            elif action == 'activate':
                page.bring_to_front()
            elif action == 'wait':
                page.wait_for_timeout(250)
            else:
                control = _control(page, selector, action)
                control.click(timeout=3000)
                _emit(log, action)
    except StopIteration as done:
        _target(page, expected_url)
        if done.value['status'] == 'restored':
            _emit(log, 'restored')
        return done.value
    except SellerspriteLoginRequired:
        raise
    except Exception as error:
        # 不输出网页表单、异常中的DOM快照或凭据，只报告故障类型。
        raise SellerspriteLoginRequired(f'插件自动登录界面操作失败（{type(error).__name__}），页面及进度保留') from None
    finally:
        flow.close()


async def ensure_sellersprite_plugin_login_async(page, panel_selector, *, expected_url=None, log=None, timeout=20):
    """异步调用须置于业务已有的UI锁内，保留下载监听和原下载目录。"""
    expected_url = expected_url or page.url
    flow = _actions(timeout)
    value = None
    try:
        while True:
            action = flow.send(value)
            value = None
            selector = panel_selector
            if isinstance(action, tuple):
                action, selector = action
            _target(page, expected_url)
            if action == 'probe':
                value = await page.evaluate(PROBE, panel_selector)
            elif action == 'activate':
                await page.bring_to_front()
            elif action == 'wait':
                await page.wait_for_timeout(250)
            else:
                control = _control(page, selector, action)
                await control.click(timeout=3000)
                _emit(log, action)
    except StopIteration as done:
        _target(page, expected_url)
        if done.value['status'] == 'restored':
            _emit(log, 'restored')
        return done.value
    except SellerspriteLoginRequired:
        raise
    except Exception as error:
        raise SellerspriteLoginRequired(f'插件自动登录界面操作失败（{type(error).__name__}），页面及进度保留') from None
    finally:
        flow.close()
