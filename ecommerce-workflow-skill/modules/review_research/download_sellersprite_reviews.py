"""通过项目 Chrome 的卖家精灵插件下载评论，保存原文件和可追溯的评论 JSON。"""

from __future__ import annotations

import argparse
import sys
from collections import Counter, deque
from datetime import date, datetime, timezone
import hashlib
import json
import math
from pathlib import Path
import re
import tempfile
import time
from urllib.parse import urlparse

from openpyxl import load_workbook


PANEL = "#seller-sprite-extension-quick-view-listing"
REQUIRED_HEADERS = {"ASIN", "标题", "内容", "VP评论", "Vine Voice评论", "星级", "评论链接", "评论时间"}

# 评论导出可混合各国来源；此名单独立于完整业务采集支持哪些站点。
AMAZON_REVIEW_DOMAINS = frozenset({
    'amazon.com','amazon.ca','amazon.com.mx','amazon.com.br',
    'amazon.co.uk','amazon.de','amazon.fr','amazon.it','amazon.es',
    'amazon.nl','amazon.se','amazon.pl','amazon.com.be','amazon.ie',
    'amazon.co.jp','amazon.in','amazon.com.au','amazon.sg',
    'amazon.ae','amazon.sa','amazon.com.tr','amazon.eg','amazon.co.za','amazon.cn',
})


sys.path.insert(0, str((Path(__file__).resolve().parent / "..").resolve()))
from shared.browser_runtime import assert_project_browser, get_cdp_url
from shared.failure_evidence import capture_failure
from shared.amazon_access import (
    AmazonAccessRequired, ensure_amazon_access, goto_amazon, is_amazon_access_url, pending_amazon_access_page,
)
from shared.sellersprite_plugin_login import (
    ensure_sellersprite_plugin_login, sellersprite_plugin_login_required,
)
from shared.product_identity import product_asin, product_url, site_from_product_url, resolve_product_site
from shared.marketplaces import get_marketplace, amazon_postal_code_matches, ensure_amazon_postal_code

class NeedsUserAction(RuntimeError):
    """需要保留页面，交给用户处理登录或真人验证。"""


def now_iso() -> str:
    return datetime.now(timezone.utc).isoformat()


def asin_from_input(value: str) -> str:
    """接受已配置站点的商品链接或十位 ASIN，不从文件名猜站点。"""
    return product_asin(value)


def text(value) -> str:
    return str(value).strip() if value is not None else ""


def source_flag(value) -> bool:
    """导出表用 Y 表示有标记；空白仅表示导出文件未标记。"""
    marker = text(value).upper()
    if marker not in {"", "Y", "N"}:
        raise ValueError(f"未知的 VP/Vine 标记：{marker}")
    return marker == "Y"


def helpful_count(value) -> int:
    """赞同数空白按零处理；拒绝负数、缩写和非整数，避免错误排序。"""
    if value is None or text(value) == "":
        return 0
    if isinstance(value, bool):
        raise ValueError("赞同数不能是布尔值")
    if isinstance(value, float) and not math.isfinite(value):
        raise ValueError("赞同数必须是有限的非负整数")
    if isinstance(value, (int, float)):
        if value >= 0 and value == int(value):
            return int(value)
    elif re.fullmatch(r"(?:\d+|\d{1,3}(?:,\d{3})+)", text(value)):
        return int(text(value).replace(",", ""))
    raise ValueError(f"赞同数必须是非负整数：{value}")


def json_value(value):
    return value.isoformat() if isinstance(value, (date, datetime)) else value


def read_export(path: Path, asin: str, *, validated_source: dict | None = None, site=None) -> dict:
    """只读校验下载表；保留所有原始字段，不擅自筛选评论或补造子体 ASIN。"""
    asin = asin_from_input(asin)
    if validated_source and validated_source.get('source') == 'user_provided_review_export':
        from review_research.user_review_source import read_annotated_source
        return read_annotated_source(path, asin, validated_source)
    if Path(path).suffix.lower() == '.json':
        from review_research.user_review_source import SOURCE as USER_SOURCE, MISSING, read_user_source
        if json.loads(Path(path).read_text(encoding='utf-8-sig')).get('source') in (USER_SOURCE, MISSING):
            return read_user_source(path, asin)
        from review_research.missing_review_entry import SOURCE, read_notice
        if json.loads(Path(path).read_text(encoding='utf-8-sig')).get('source') == SOURCE:
            return read_notice(path, asin)
        from review_research.no_public_reviews import read_evidence
        return read_evidence(path, asin)
    # 原始评论可以来自其它国家，业务站点只按调用方或下载文件标记确定。
    filename_site = re.search(r'-([A-Z]{2})-Reviews(?:-|\.)', path.name, re.I)
    detected_site = get_marketplace(filename_site[1]).code if filename_site else None
    selected_site = get_marketplace(site).code if site else detected_site
    if detected_site and selected_site != detected_site:
        raise ValueError('评论下载文件站点与本批站点不一致')
    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        if '评论信息' in workbook.sheetnames:
            from review_research.sellersprite_web_export import read_web_export
            return read_web_export(path, asin, validated_source=validated_source)
        # 导出页签包含下载目标和条数；不能仅凭调用参数给一份无关文件贴上目标 ASIN。
        candidates = [sheet for sheet in workbook if re.fullmatch(
            rf"{re.escape(asin)}-Reviews\(\d+\)", sheet.title, re.I)]
        if len(candidates) != 1:
            raise ValueError(f"未找到唯一的 {asin}-Reviews(条数) 页，拒绝导入错商品文件")
        sheet = candidates[0]
        rows = sheet.iter_rows(values_only=True)
        headers = [text(value) for value in next(rows, ())]
        if not REQUIRED_HEADERS.issubset(headers) or len(headers) != len(set(headers)):
            raise ValueError("评论导出表头缺失或重复，请核对插件导出格式")
        reviews = []
        for row_number, row in enumerate(rows, 2):
            if not any(value is not None and text(value) for value in row):
                continue
            raw = {key: json_value(value) for key, value in zip(headers, row)}
            rating_value = raw.get("星级")
            try:
                rating = float(rating_value)
            except (ValueError, TypeError):
                raise ValueError(f"第 {row_number} 行星级无效：{rating_value}") from None
            if rating not in {1, 2, 3, 4, 5} or isinstance(rating_value, bool):
                raise ValueError(f"第 {row_number} 行星级必须是 1～5")
            url = text(raw.get("评论链接"))
            parsed = urlparse(url)
            match = re.search(r"/(?:customer-reviews|srp/-)/([A-Z0-9]+)(?:/|$)", parsed.path)
            # 插件导出会包含其它国家评论，只接受明确的Amazon站点并保留原链接。
            hostname = (parsed.hostname or "").removeprefix("www.")
            if (parsed.scheme != "https" or hostname not in AMAZON_REVIEW_DOMAINS or not match
                    or parsed.username or parsed.password or parsed.port not in (None,443)):
                raise ValueError(f"第 {row_number} 行缺少有效的Amazon评论链接")
            row_asin = text(raw.get("ASIN")).upper()
            if row_asin and not re.fullmatch(r"[A-Z0-9]{10}", row_asin):
                raise ValueError(f"第 {row_number} 行原始 ASIN 无效")
            reviews.append({
                "asin": asin, "source_row_asin": row_asin or None,
                "review_id": match[1], "rating": int(rating),
                "title": text(raw.get("标题")), "body": text(raw.get("内容")),
                "title_translated": text(raw.get("标题(翻译)")),
                "body_translated": text(raw.get("内容(翻译)")),
                "verified": source_flag(raw.get("VP评论")),
                "vine": source_flag(raw.get("Vine Voice评论")),
                "helpful_count": helpful_count(raw.get("赞同数")) if "赞同数" in headers else None,
                "date_text": text(raw.get("评论时间")), "variant": text(raw.get("型号")),
                "country": text(raw.get("所属国家")), "review_url": url,
                "source_sheet": sheet.title, "source_row": row_number, "raw": raw,
            })
        declared_count = int(re.search(r"\((\d+)\)$", sheet.title)[1])
        if declared_count != len(reviews):
            raise ValueError(f"页签声明 {declared_count} 条，实际 {len(reviews)} 条，数量不一致")
        unique_count = len({item["review_id"] for item in reviews})
        if unique_count != len(reviews):
            raise ValueError("导出文件存在重复评论 ID，需核对后再用于分析")
        warnings = []
        missing_asin = sum(item["source_row_asin"] is None for item in reviews)
        other_asin = sum(item["source_row_asin"] not in {None, asin} for item in reviews)
        # 用户已确认 ASIN 空白可以接受；保留空值及计数，不将其作为错误或阻断条件。
        if other_asin:
            warnings.append(f"{other_asin} 条评论带其它子体 ASIN，保留原值；默认合并有原始ASIN的变体评论，用户明确指定后再筛选")
        empty_body = sum(not item["body"] for item in reviews)
        if empty_body:
            warnings.append(f"{empty_body} 条评论正文为空，保留原记录供用户核查，不补造或删除")
        if not reviews:
            warnings.append("导出文件为空，不能据此断言该商品没有评论")
        translation = {
            "columns_present": {"标题(翻译)", "内容(翻译)"}.issubset(headers),
            "missing_title_rows": [r["source_row"] for r in reviews if r["title"] and not r["title_translated"]],
            "missing_body_rows": [r["source_row"] for r in reviews if r["body"] and not r["body_translated"]],
        }
        translation["complete"] = (translation["columns_present"] and not translation["missing_title_rows"]
                                   and not translation["missing_body_rows"])
        if not translation["complete"]:
            warnings.append("部分译文为空，原文件保持不变，按评论原文继续分析，无需补下载。")
        return {
            "schema": "sellersprite-reviews.v1", "asin": asin, "site": selected_site,
            "source_sheet": sheet.title,
            "source": "sellersprite_plugin_export", "source_file": str(path.resolve()),
            "source_sha256": hashlib.sha256(path.read_bytes()).hexdigest(),
            "read_at": now_iso(), "review_count": len(reviews),
            "headers": headers,
            "blank_source_asin_count": missing_asin,
            "rating_counts": dict(sorted(Counter(str(r["rating"]) for r in reviews).items())),
            "verified_count": sum(r["verified"] for r in reviews),
            "vine_count": sum(r["vine"] for r in reviews),
            "trusted_count": sum(r["verified"] or r["vine"] for r in reviews),
            "all_amazon_reviews_confirmed": False, "translation": translation,
            "warnings": warnings, "reviews": reviews,
        }
    finally:
        workbook.close()


def write_json(path: Path, payload: dict) -> None:
    """逐商品写检查点，避免后续商品失败导致已完成记录丢失。"""
    temporary = path.with_suffix(path.suffix + ".tmp")
    temporary.write_text(json.dumps(payload, ensure_ascii=False, indent=2) + "\n", encoding="utf-8", newline="\n")
    temporary.replace(path)


def check_product(page, asin: str, postal_code='10001', site='US') -> None:
    """处理已知确认页后，核对网页和插件ASIN。"""
    try:
        ensure_amazon_access(page, expected_url=product_url(asin, site))
    except AmazonAccessRequired as error:
        raise NeedsUserAction(str(error)) from error
    try:
        matched = asin_from_input(page.url) == asin and site_from_product_url(page.url) == get_marketplace(site).code
    except ValueError:
        matched = False
    if not matched:
        raise ValueError("页面跳转或 ASIN 不一致，请人工核对商品或登录/验证码页面")
    panel = page.locator(PANEL)
    panel.wait_for(state="visible", timeout=45_000)
    try:
        ensure_sellersprite_plugin_login(page, PANEL, expected_url=product_url(asin, site))
    except AmazonAccessRequired as error:
        raise NeedsUserAction(str(error)) from error
    location = page.locator('#glow-ingress-line2').inner_text(timeout=10000)
    if not amazon_postal_code_matches(location, postal_code):
        postal = ensure_amazon_postal_code(page, postal_code)
        if postal['status'] not in ('success', 'already-set'):
            raise NeedsUserAction(f'商品页配送邮编设置失败：{postal.get("error") or location}')
    found = re.search(r"ASIN\s*[:：]\s*([A-Z0-9]{10})\b", panel.inner_text(), re.I)
    if not found or found[1].upper() != asin:
        raise ValueError("卖家精灵插件 ASIN 与目标不一致")


def continue_after_user_check(page) -> bool:
    """只在真人框已经勾选后点击继续；本函数不会主动勾选验证框。"""
    if "/checkpoint/" not in urlparse(page.url).path:
        return False
    checkbox = page.locator("#continueCheck")
    if checkbox.count() != 1 or not checkbox.is_checked():
        return False
    button = page.get_by_role("button", name="Continue shopping", exact=True)
    if button.count() == 1 and button.is_enabled():
        button.click(timeout=5000)
        return True
    return False


def export_status(payload: dict, success: str) -> str:
    """译文为空不影响原文分析；保留翻译信息，普通空文件仍单独处理。"""
    if payload.get('review_availability') in ('no_public_reviews', 'no_download_entry'):
        return payload['review_availability']
    if not payload["review_count"]:
        return "empty_export"
    return success


def check_review_export_failure(panel_text: str) -> None:
    """插件明确失败时立即交给 AI 恢复，避免仍等待下载超时或误记为无评论。"""
    if re.search(r'评论(?:收集|采集|下载|导出)失败', panel_text):
        if re.search(r'需要登录\s*(?:亚马逊|Amazon)', panel_text, re.I):
            raise NeedsUserAction('评论导出提示需要Amazon买家登录，插件本身仍正常；保留原页后恢复')
        raise RuntimeError('卖家精灵明确提示评论收集或导出失败，原页面及已成功项保留，待AI定点恢复')


def review_progress_text(panel_text: str) -> str:
    """兼容百分比前的中文省略号、换行及采集和翻译阶段。"""
    match = re.search(r'(下载中|收集中|采集中|翻译中)\s*[.。…⋯\s]*([0-9]{1,3})\s*[%％]', panel_text)
    return f'{match[1]} {match[2]}%' if match else ''


class DownloadDiagnostics:
    """有限保存下载事件归属，不记录网址、文件名、凭据或完整CDP报文。"""

    def __init__(self):
        self.events = deque(maxlen=200)
        self.counts = Counter()
        self.started_at = time.monotonic()

    @staticmethod
    def identifier(value):
        return hashlib.sha256(str(value).encode('utf-8')).hexdigest()[:16] if value else None

    def record(self, kind, event, accepted):
        self.counts[f'{kind}_{"accepted" if accepted else "ignored"}'] += 1
        item = {'event': kind, 'seconds': round(time.monotonic() - self.started_at, 3),
                'accepted': bool(accepted), 'guid_hash': self.identifier(event.get('guid'))}
        if kind == 'begin':
            item['frame_hash'] = self.identifier(event.get('frameId'))
        else:
            state = event.get('state')
            item['state'] = state if state in ('inProgress', 'completed', 'canceled') else 'unknown'
            for key in ('receivedBytes', 'totalBytes'):
                value = event.get(key)
                if type(value) in (int, float) and math.isfinite(value) and value >= 0:
                    item[key] = value
        self.events.append(item)

    def save(self, destination, trackers):
        try:
            destination.mkdir(parents=True, exist_ok=True)
            write_json(destination / 'download-events.json', {
                'schema': 'download-events.v1', 'counts': dict(self.counts),
                'events': list(self.events), 'event_limit': self.events.maxlen,
                'trackers': [{'frame_hash': self.identifier(getattr(t, 'frame_id', None)),
                              'guid_hash': self.identifier(t.guid), 'started': bool(t.started),
                              'state': t.state if t.state in ('inProgress', 'completed', 'canceled') else None,
                              'has_filename': bool(t.filename), 'validation_error': bool(t.error)}
                             for t in trackers],
            })
        except Exception:
            # 诊断落盘失败不得覆盖原来的业务异常或改变下载行为。
            print('下载事件摘要未能保存，请保留本次运行日志。', file=sys.stderr, flush=True)


class NamedDownload:
    """使用 Chrome 原始文件名落盘，避免 Playwright 的随机编号出现在下载列表。"""

    def __init__(self, page, destination: Path):
        self.page = page
        self.destination = destination.resolve()
        self.session = None
        self.guid = None
        self.filename = None
        self.state = None
        self.file_path = None
        self.error = None
        self.started = False
        self.received_bytes = 0
        self.last_progress_at = None
        self.diagnostics = DownloadDiagnostics()

    def __enter__(self):
        frame_session = self.page.context.new_cdp_session(self.page)
        try:
            self.frame_id = frame_session.send("Page.getFrameTree")["frameTree"]["frame"]["id"]
        finally:
            frame_session.detach()
        self.session = self.page.context.browser.new_browser_cdp_session()
        self.session.on("Browser.downloadWillBegin", self.on_begin)
        self.session.on("Browser.downloadProgress", self.on_progress)
        try:
            self.session.send("Browser.setDownloadBehavior", {
                "behavior": "allow", "downloadPath": str(self.destination), "eventsEnabled": True,
            })
        except Exception:
            self.session.detach()
            raise
        return self

    def on_begin(self, event: dict) -> None:
        # 只接收本商品页发起的下载；其它标签页的下载事件不能冒充本次结果。
        accepted = event.get('frameId') == self.frame_id and self.guid is None and bool(event.get('guid'))
        self.diagnostics.record('begin', event, accepted)
        if not accepted:
            return
        filename = event.get("suggestedFilename", "")
        self.guid = event.get("guid")
        self.last_progress_at = time.monotonic()
        if (not filename or Path(filename).name != filename or "\\" in filename
                or ":" in filename or not filename.lower().endswith(".xlsx")):
            self.error = "收到的文件名不是预期的评论 Excel"
            return
        self.filename = filename

    def on_progress(self, event: dict) -> None:
        accepted = self.guid is not None and event.get('guid') == self.guid
        self.diagnostics.record('progress', event, accepted)
        if not accepted:
            return
        received = event.get('receivedBytes')
        state = event.get('state')
        if state != self.state or (type(received) in (int, float) and math.isfinite(received)
                                   and received > self.received_bytes):
            self.last_progress_at = time.monotonic()
        if type(received) in (int, float) and math.isfinite(received) and received > self.received_bytes:
            self.received_bytes = received
        self.state = state
        if event.get("filePath"):
            self.file_path = event["filePath"]

    def completed_path(self) -> Path:
        if self.error:
            raise ValueError(self.error)
        if self.state != "completed" or not self.filename:
            raise RuntimeError("浏览器下载尚未完成")
        # 新建的独立目录没有同名旧文件；有实际路径时仍核对目录，避免读错其它下载。
        path = Path(self.file_path).resolve() if self.file_path else self.destination / self.filename
        if path.parent != self.destination or not path.name.lower().endswith(".xlsx"):
            raise ValueError("下载文件路径不在当前商品输出目录")
        if not path.is_file():
            raise RuntimeError("浏览器报告完成，但评论文件尚未落盘")
        return path

    def __exit__(self, *args):
        self.diagnostics.save(self.destination, [self])
        if self.session is not None:
            try:
                # 未结束的导出保留落盘目录，确认跳转不能把后续文件丢到其它目录。
                if self.started and self.state not in ('completed', 'canceled'):
                    self.session.send('Browser.setDownloadBehavior', {
                        'behavior':'allow', 'downloadPath':str(self.destination), 'eventsEnabled':False})
                else:
                    self.session.send('Browser.setDownloadBehavior', {'behavior':'default', 'eventsEnabled':False})
            finally:
                self.session.detach()


def download_one(page, asin: str, destination: Path, timeout: float, postal_code=None, site='US') -> dict:
    """按实测页面流程点一次按钮；以真实下载事件和文件校验为完成依据。"""
    started = time.monotonic()
    postal_code = postal_code or get_marketplace(site).postal_code
    try:
        pending = pending_amazon_access_page(page.context)
        if pending is not None:
            ensure_amazon_access(pending)
        goto_amazon(page, product_url(asin, site))
    except AmazonAccessRequired as error:
        page.bring_to_front()
        raise NeedsUserAction(str(error)) from error
    check_product(page, asin, postal_code, site=site)
    panel = page.locator(PANEL)
    button = panel.get_by_text("评论下载", exact=True)
    if button.count() == 0:
        from review_research.missing_review_entry import save_notice
        return save_notice(asin, page.url, destination)
    button.wait_for(state="visible", timeout=15_000)
    if button.count() != 1:
        raise ValueError("评论下载入口不唯一，停止以免误点")
    # 先悬停展开提示层，再勾选翻译；不能先点下载后才改变选项。
    button.hover(timeout=10_000)
    translate = page.get_by_role("checkbox", name="翻译标题和内容", exact=True)
    label = page.get_by_text("翻译标题和内容", exact=True)
    label.wait_for(state="visible", timeout=10_000)
    # 插件隐藏原生 input，用可见文字标签控制复选框；读取 input 状态确认选中。
    if not translate.is_checked():
        label.click(timeout=10_000)
    if not translate.is_checked():
        raise RuntimeError("翻译标题和内容未勾选，停止下载")
    print(f"[{asin}] 已勾选翻译标题和内容", flush=True)
    last_progress = ""
    with NamedDownload(page, destination) as download:
        download_started = time.monotonic()
        download.started = True
        button.click(timeout=10_000)
        deadline = time.monotonic() + timeout
        foreground_checked = False
        last_activity = download_started
        while download.state != "completed" and time.monotonic() < deadline:
            if is_amazon_access_url(page.url):
                check_product(page, asin, postal_code, site=site)
            if download.error:
                raise ValueError(download.error)
            if download.state == "canceled":
                raise RuntimeError("浏览器已取消评论下载，未生成完整数据源")
            if page.is_closed():
                raise RuntimeError("下载页面已关闭")
            text = panel.inner_text(timeout=3000)
            if download.state == 'completed':
                break
            check_review_export_failure(text)
            if sellersprite_plugin_login_required(page, PANEL):
                # 原导出已启动，恢复登录后只等待原下载，不再点击评论下载。
                check_product(page, asin, postal_code, site=site)
                text = panel.inner_text(timeout=3000)
                check_review_export_failure(text)
            progress = review_progress_text(text)
            if progress and progress != last_progress:
                last_progress = progress
                last_activity = time.monotonic()
                print(f"[{asin}] {last_progress}", flush=True)
            last_activity = max(last_activity, download.last_progress_at or download_started)
            if not foreground_checked and time.monotonic() - last_activity >= 60:
                # 后台冻结时只唤醒原商品页并核对，不刷新、不重新触发导出。
                page.bring_to_front()
                check_product(page, asin, postal_code, site=site)
                foreground_checked = True
            page.wait_for_timeout(500)
        if download.state != "completed":
            raise TimeoutError(f"{timeout:g} 秒内未收到下载文件；最后进度：{last_progress or '未出现'}。请检查插件登录或提示；不自动重复点击")
        path = download.completed_path()
        check_product(page, asin, postal_code, site=site)
        payload = read_export(path, asin, site=site)
        payload.update({"page_url": page.url, "downloaded_at": now_iso(), "translation_requested": True,
                        "download_seconds": round(time.monotonic() - download_started, 2),
                        "elapsed_seconds": round(time.monotonic() - started, 2)})
        write_json(destination / "reviews.json", payload)
        return {"asin": asin, "status": export_status(payload, "downloaded"),
                "source_file": str(path.resolve()), "reviews_file": str((destination / "reviews.json").resolve()),
                "review_count": payload["review_count"], "elapsed_seconds": payload["elapsed_seconds"],
                "download_seconds": payload["download_seconds"], "translation": payload["translation"],
                "warnings": payload["warnings"]}


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("items", nargs="+", help="一个或多个 ASIN / 已配置站点商品链接")
    parser.add_argument('--site', help='省略时按输入商品链接识别站点')
    parser.add_argument("--output-dir", required=True, type=Path, help="本地输出父目录；每次创建独立运行目录")
    parser.add_argument("--cdp")
    parser.add_argument("--download-timeout", type=float, default=180)
    parser.add_argument('--postal-code')
    parser.add_argument("--import-file", type=Path, help="只读校验已下载文件，仅支持一个 ASIN，不连接浏览器")
    args = parser.parse_args()
    try:
        asins = list(dict.fromkeys(asin_from_input(item) for item in args.items))
        args.site = resolve_product_site(args.items, args.site)
        args.postal_code = args.postal_code or get_marketplace(args.site).postal_code
    except ValueError as error:
        parser.error(str(error))
    if not 0 < args.download_timeout < float("inf"):
        parser.error("下载超时必须为有限正数")
    if args.import_file and len(asins) != 1:
        parser.error("--import-file 只能对应一个 ASIN")
    args.output_dir.mkdir(parents=True, exist_ok=True)
    run_dir = Path(tempfile.mkdtemp(prefix="sellersprite-reviews-", dir=args.output_dir)).resolve()
    manifest = {"schema": "sellersprite-review-downloads.v1", "started_at": now_iso(),
                "requested_asins": asins, "site": args.site, "products": []}
    manifest_path = run_dir / "manifest.json"
    write_json(manifest_path, manifest)
    print(f"输出目录：{run_dir}", flush=True)
    if args.import_file:
        payload = read_export(args.import_file, asins[0], site=args.site)
        write_json(run_dir / "reviews.json", payload)
        manifest["products"].append({"asin": asins[0], "status": export_status(payload, "imported"),
                                     "source_file": payload["source_file"], "reviews_file": str(run_dir / "reviews.json"),
                                     "review_count": payload["review_count"], "translation": payload["translation"]})
    else:
        from playwright.sync_api import sync_playwright

        # 使用项目已有本地连接，不依赖 ChatGPT 扩展，不读取凭据，也不关闭用户浏览器。
        with sync_playwright() as runtime:
            browser = runtime.chromium.connect_over_cdp(assert_project_browser(args.cdp or get_cdp_url()), timeout=20_000)
            # CDP 连接本身会让 Playwright 接管下载；先立即恢复，避免导航失败时遗留随机命名。
            setup_session = browser.new_browser_cdp_session()
            try:
                setup_session.send("Browser.setDownloadBehavior", {"behavior": "default", "eventsEnabled": False})
            finally:
                setup_session.detach()
            if not browser.contexts:
                raise RuntimeError("未找到项目浏览器上下文，请先启动项目专用浏览器")
            context = browser.contexts[0]
            for asin in asins:
                destination = run_dir / asin
                destination.mkdir()
                page = context.new_page()
                keep_page = False
                try:
                    result = download_one(page, asin, destination, args.download_timeout, args.postal_code, site=args.site)
                except Exception as error:
                    keep_page = True
                    result = {"asin": asin, "status": "needs_user_action" if isinstance(error, NeedsUserAction) else "failed", "error": str(error)}
                    # 复用原截图路径并补充只读证据索引，原错误不被采集失败覆盖。
                    path = capture_failure(page, destination/'failure-evidence', error,
                                           context={'stage': 'review_download', 'asin': asin, 'action': 'export_reviews'},
                                           screenshot_path=destination/'failure.png')
                    result['failure_evidence'] = [path] if path else []
                finally:
                    if not keep_page and not page.is_closed():
                        page.close()
                manifest["products"].append(result)
                write_json(manifest_path, manifest)
                print(json.dumps(result, ensure_ascii=False), flush=True)
                if keep_page:
                    completed = {item["asin"] for item in manifest["products"]}
                    manifest["products"].extend({"asin": pending, "status": "not_attempted"}
                                                for pending in asins if pending not in completed)
                    break
    manifest["finished_at"] = now_iso()
    write_json(manifest_path, manifest)
    print(f"结果清单：{manifest_path}", flush=True)
    return 0 if all(item["status"] in {"downloaded", "imported", "incomplete_translation",
                                       "no_public_reviews", "no_download_entry"}
                    for item in manifest["products"]) else 1


if __name__ == "__main__":
    raise SystemExit(main())
