"""生成卖家精灵 AI 找竞品报告并原样导出 Excel。"""

from __future__ import annotations

import argparse
import math
import re
import sys
import tempfile
import time
from datetime import datetime
from pathlib import Path
from zipfile import ZipFile

from openpyxl import load_workbook

SKILL_ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(SKILL_ROOT / "modules"))
from shared.browser_runtime import assert_project_browser, CONFIG_PATH, get_cdp_url
from shared.browser_tabs import track_task_page, complete_task_page, close_completed_task_page
from shared.paths import filesystem_path
from shared.marketplaces import SITE_RULES, normalize_site_code, get_marketplace


AI_COMPETITOR_URL = "https://www.sellersprite.com/v3/ai-history/cl"
DEFAULT_SITE = "US"
DEFAULT_COMPETITOR_COUNT = 150

SITE_LABELS = {code: item['ai_label'] for code, item in SITE_RULES.items()}

COMPETITOR_COUNTS = (20, 30, 50, 75, 100, 150)
TERMINAL_FAILURE_STATUSES = {
    "FAILED",
    "ERROR",
    "NO_DATA",
    "EXCEED_LIMIT",
    "INSUFFICIENT_QUOTA",
    "NOT_FOUND",
}


class FlowError(RuntimeError):
    """业务步骤未达到可核验的预期状态。"""


def normalize_asin(value: str) -> str:
    asin = value.strip().upper()
    if not re.fullmatch(r"B0[A-Z0-9]{8}", asin):
        raise ValueError(
            f"ASIN 格式不正确：{value!r}。当前页面要求单个 B0 开头的 10 位 ASIN"
        )
    return asin


def validate_settings(site: str, competitor_count: int) -> tuple[str, int]:
    site_code = normalize_site_code(site)
    if site_code not in SITE_LABELS:
        raise ValueError(f"不支持的站点：{site}。可选：{', '.join(SITE_LABELS)}")
    if competitor_count not in COMPETITOR_COUNTS:
        raise ValueError(
            f"不支持的竞品数量：{competitor_count}。可选：{COMPETITOR_COUNTS}"
        )
    return site_code, competitor_count


def output_path(
    output_dir: Path, site: str, asin: str, now: datetime | None = None
) -> Path:
    date_text = (now or datetime.now()).strftime("%Y%m%d")
    base = output_dir / f"AI-Competitor-{site}-{asin}-{date_text}"
    candidate = base.with_suffix(".xlsx")
    index = 2
    while candidate.exists():
        candidate = base.with_name(f"{base.name}-{index}").with_suffix(".xlsx")
        index += 1
    return candidate


def workbook_summary(path: Path) -> dict[str, object]:
    if not path.is_file() or path.stat().st_size == 0:
        raise FlowError(f"导出文件不存在或为空：{path}")
    try:
        with ZipFile(path) as archive:
            if archive.testzip() is not None:
                raise FlowError(f"Excel 压缩包存在损坏部件：{path}")
        workbook = load_workbook(path, read_only=True, data_only=True)
        try:
            if "Competitor Analysis" not in workbook.sheetnames:
                raise FlowError("Excel 缺少 Competitor Analysis 工作表")
            sheet = workbook["Competitor Analysis"]
            rows = sheet.iter_rows(values_only=True)
            header = [str(value or "").strip().upper() for value in next(rows, ())]
            if "ASIN" not in header:
                raise FlowError("竞品表缺少 ASIN 列")
            asin_index = header.index("ASIN")
            data_rows = 0
            invalid_rows = []
            for row in rows:
                value = str(row[asin_index] or "").strip().upper() if len(row) > asin_index else ""
                if not value:
                    continue
                if not re.fullmatch(r"[A-Z0-9]{10}", value):
                    invalid_rows.append(value)
                    continue
                data_rows += 1
            dimension = sheet.calculate_dimension(force=True)
            if not data_rows:
                if invalid_rows:
                    raise FlowError("竞品表仅含无效 ASIN")
                raise FlowError("竞品表没有有效商品数据")
        finally:
            workbook.close()
    except Exception as exc:
        raise FlowError(f"Excel 文件无法打开：{path}：{exc}") from exc

    return {
        "size": path.stat().st_size,
        "data_rows": data_rows,
        "invalid_asins": invalid_rows,
        "dimension": dimension,
    }


def _field_input(page, label: str):
    return (
        page.locator(".panel-field")
        .filter(has_text=label)
        .locator("input.el-input__inner")
        .first
    )


def _select_option(page, field, option_text: str | tuple[str, ...]) -> str:
    acceptable = (option_text,) if isinstance(option_text, str) else option_text
    field.scroll_into_view_if_needed()
    select = field.locator(
        "xpath=ancestor::*[contains(concat(' ', normalize-space(@class), ' '),"
        " ' el-select ')][1]"
    ).first
    select.click()
    options = page.locator(".el-select-dropdown__item")
    deadline = time.monotonic() + 10
    while time.monotonic() < deadline:
        for index in range(options.count()):
            option = options.nth(index)
            selected_text = option.inner_text().strip() if option.is_visible() else ''
            if selected_text in acceptable:
                option.click()
                page.wait_for_timeout(200)
                if field.input_value().strip() != selected_text:
                    raise FlowError(
                        f"下拉选项未生效：期望 {option_text!r}，实际 "
                        f"{field.input_value()!r}"
                    )
                return selected_text
        page.wait_for_timeout(100)
    raise FlowError(f"未找到可点击的下拉选项：{option_text}")


def _get_submissions(page) -> list[dict]:
    result = page.evaluate(
        """async () => {
            const response = await fetch(
                "/v3/api/ai-analysis/get-submitted",
                {credentials: "include"}
            );
            return await response.json();
        }"""
    )
    if not result.get("success"):
        raise FlowError(f"读取已提交任务失败：{result.get('code')} {result.get('message') or ''}")
    submissions = result.get("data") or []
    if not isinstance(submissions, list):
        raise FlowError("已提交任务列表格式异常")
    return submissions


def _get_task(page, task_id: str) -> dict:
    result = page.evaluate(
        """async (taskId) => {
            const response = await fetch(
                `/v3/api/ai-analysis/task/${taskId}`,
                {credentials: "include"}
            );
            return await response.json();
        }""",
        task_id,
    )
    if not result.get("success"):
        raise FlowError(f"读取任务失败：{result.get('code')} {result.get('message') or ''}")
    return result.get("data") or {}


def wait_for_submission(
    page,
    previous_task_ids: set[str],
    asin: str,
    timeout: float = 30,
) -> str:
    deadline = time.monotonic() + timeout
    while time.monotonic() < deadline:
        for item in _get_submissions(page):
            task_id = str(item.get("taskId") or "")
            title = str(item.get("tabTitle") or "")
            if task_id and task_id not in previous_task_ids and asin in title:
                return task_id
        page.wait_for_timeout(500)

    errors = page.locator(".el-message").all_inner_texts()
    detail = "；".join(text.strip() for text in errors if text.strip())
    raise FlowError(f"提交后未找到新任务，请检查历史任务后续跑，避免重复生成{f'：{detail}' if detail else ''}")


def wait_for_completion(page, task_id: str, timeout: float) -> dict:
    deadline = time.monotonic() + timeout
    last_status: str | None = None
    last_reported = 0.0
    while True:
        data = _get_task(page, task_id)
        status = str(data.get("taskStatus") or "")
        if status != last_status:
            print(f"[任务] {task_id}：{status}", flush=True)
            last_status = status
        if status == "COMPLETED":
            return data
        if status in TERMINAL_FAILURE_STATUSES:
            raise FlowError(
                f"任务失败：{status}；{data.get('taskErrMsg') or '页面未提供错误详情'}"
            )
        if time.monotonic() >= deadline:
            raise FlowError(
                f"等待报告超时（{timeout:g} 秒），最后状态：{status or 'UNKNOWN'}"
            )
        now = time.monotonic()
        if now - last_reported >= 30:
            print(
                f"[等待] 已等待 {timeout - (deadline - now):.0f} 秒，"
                f"状态 {status or 'UNKNOWN'}",
                flush=True,
            )
            last_reported = now
        page.wait_for_timeout(5000)


def prepare_form(
    page, asin: str, site: str, competitor_count: int
) -> None:
    page.goto(AI_COMPETITOR_URL, wait_until="domcontentloaded")
    submit = page.get_by_role(
        "button", name=re.compile("立即生成解读报告")
    )
    try:
        submit.wait_for(state="visible", timeout=30_000)
    except Exception as exc:
        if "/user/login" in page.url:
            raise FlowError("项目浏览器尚未登录卖家精灵") from exc
        raise FlowError("AI-找竞品页面未正常加载") from exc

    site_field = _field_input(page, "选择站点")
    count_field = _field_input(page, "选择相关竞品数量")
    selected_site_label = _select_option(page, site_field, tuple(dict.fromkeys((SITE_LABELS[site], *get_marketplace(site).seller_sprite_labels))))
    _select_option(page, count_field, f"{competitor_count}个相关竞品")

    asin_input = page.locator('textarea[placeholder*="ASIN"]').first
    asin_input.fill(asin)

    dedup_label = page.locator("label.el-checkbox").filter(has_text="变体去重").first
    dedup = dedup_label.locator("input[type=checkbox]").first
    if not dedup.is_checked():
        dedup_label.click()
        page.wait_for_timeout(200)

    actual = {
        "site": site_field.input_value().strip(),
        "count": count_field.input_value().strip(),
        "asin": asin_input.input_value().strip(),
        "variant_dedup": dedup.is_checked(),
    }
    expected = {
        "site": selected_site_label,
        "count": f"{competitor_count}个相关竞品",
        "asin": asin,
        "variant_dedup": True,
    }
    if actual != expected:
        raise FlowError(f"表单核对失败：期望 {expected}，实际 {actual}")
    print(
        f"[准备完成] site={site} count={competitor_count} "
        f"asin={asin} variant_dedup=True",
        flush=True,
    )


def submit_and_export(
    page, asin: str, timeout: float, destination: Path, on_task=None
) -> tuple[str, dict[str, object]]:
    previous_task_ids = {
        str(item.get("taskId"))
        for item in _get_submissions(page)
        if item.get("taskId")
    }
    submit = page.get_by_role(
        "button", name=re.compile("立即生成解读报告")
    )
    if not submit.is_enabled():
        raise FlowError("生成报告按钮不可用")
    submit.click()

    task_id = wait_for_submission(page, previous_task_ids, asin)
    if on_task:
        on_task(task_id)
    print(f"[已提交] taskId={task_id}", flush=True)
    wait_for_completion(page, task_id, timeout)
    summary = export_completed_report(page, asin, task_id, destination)
    return task_id, summary


def export_completed_report(
    page, asin: str, task_id: str, destination: Path
) -> dict[str, object]:
    destination = filesystem_path(destination)
    page.goto(AI_COMPETITOR_URL, wait_until="domcontentloaded")
    task = _get_task(page, task_id)
    if task.get("taskStatus") != "COMPLETED":
        raise FlowError(
            f"任务尚未完成：{task_id}，状态 {task.get('taskStatus') or 'UNKNOWN'}"
        )
    if asin not in str(task.get("tabTitle") or ""):
        raise FlowError(
            f"任务 {task_id} 的 ASIN 与请求不一致：{task.get('tabTitle')}"
        )
    page.goto(
        f"https://www.sellersprite.com/v3/ai-report?id={task_id}&from=history",
        wait_until="domcontentloaded",
    )
    page.get_by_text(f"相关竞品数据列表 - ASIN: {asin}", exact=False).first.wait_for(
        state="visible", timeout=30_000
    )

    download_icon = page.locator(".operate-icon-right").filter(
        has=page.locator(".icon-download")
    ).first
    download_icon.wait_for(state="visible", timeout=30_000)
    if destination.exists():
        raise FlowError(f"目标文件已存在：{destination}")
    filesystem_path(destination.parent).mkdir(parents=True, exist_ok=True)
    with page.expect_download(timeout=60_000) as download_info:
        download_icon.click()
    download = download_info.value
    summary = save_report_download(download, destination, page.context.request)
    print(f"[已导出] {destination}", flush=True)
    return summary


def save_report_download(download, destination: Path, request_context) -> dict:
    """先校验临时文件，下载异常时只恢复同一文件，不重新生成付费报告。"""
    destination = filesystem_path(destination)
    if destination.exists():
        raise FlowError(f'目标文件已存在：{destination}')
    destination.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix='ai-export-', dir=destination.parent) as folder:
        staged = filesystem_path(Path(folder) / 'report.xlsx')
        try:
            download.save_as(staged)
            summary = workbook_summary(staged)
        except Exception as error:
            url = getattr(download, 'url', '')
            if not isinstance(url, str) or not url.startswith(('https://', 'http://')):
                raise FlowError('AI竞品原文件未完整下载，原任务已保留，可按任务ID恢复') from error
            response = request_context.get(url, timeout=60_000)
            try:
                if not response.ok:
                    raise FlowError(f'AI竞品原文件恢复失败，HTTP {response.status}，原任务保留')
                staged.write_bytes(response.body())
            finally:
                response.dispose()
            summary = workbook_summary(staged)
        staged.replace(destination)
    return summary


def run(
    *,
    asin: str,
    site: str,
    competitor_count: int,
    timeout: float,
    destination: Path,
    prepare_only: bool = False,
    existing_task_id: str | None = None,
    on_task=None,
) -> dict[str, object]:
    normalized_asin = normalize_asin(asin)
    site_code, count = validate_settings(site, competitor_count)
    if not math.isfinite(timeout) or timeout <= 0:
        raise ValueError("超时秒数必须为正数")
    if prepare_only and existing_task_id:
        raise ValueError("准备表单与续跑任务不能同时指定")
    if existing_task_id and not re.fullmatch(r"[A-Za-z0-9_-]+", existing_task_id):
        raise ValueError("任务 ID 格式无效")
    if not CONFIG_PATH.is_file():
        raise FlowError("缺少项目浏览器配置，请先运行 scripts/open_sellersprite_login_browser.ps1")

    from playwright.sync_api import sync_playwright

    runtime = sync_playwright().start()
    try:
        browser = runtime.chromium.connect_over_cdp(assert_project_browser(get_cdp_url()), timeout=20_000)
        if not browser.contexts:
            raise FlowError("项目浏览器没有可用上下文")
        page = track_task_page(browser.contexts[0].new_page(), "AI 找竞品")
        page.set_default_timeout(20_000)
        if existing_task_id:
            page.goto(AI_COMPETITOR_URL, wait_until="domcontentloaded")
            task = _get_task(page, existing_task_id)
            if normalized_asin not in str(task.get("tabTitle") or ""):
                raise FlowError(f"任务 {existing_task_id} 无法确认归属 ASIN {normalized_asin}，状态 {task.get('taskStatus')}")
            wait_for_completion(page, existing_task_id, timeout)
            summary = export_completed_report(
                page, normalized_asin, existing_task_id, destination
            )
            complete_task_page(page)
            close_completed_task_page(page)
            return {
                "site": site_code,
                "asin": normalized_asin,
                "task_id": existing_task_id,
                "report_url": (
                    f"https://www.sellersprite.com/v3/ai-report"
                    f"?id={existing_task_id}&from=history"
                ),
                "output": str(destination),
                **summary,
            }

        prepare_form(page, normalized_asin, site_code, count)
        if prepare_only:
            return {
                "prepared": True,
                "site": site_code,
                "competitor_count": count,
                "asin": normalized_asin,
                "url": page.url,
            }

        task_id, summary = submit_and_export(
            page, normalized_asin, timeout, destination, on_task
        )
        complete_task_page(page)
        close_completed_task_page(page)
        return {
            "prepared": True,
            "site": site_code,
            "competitor_count": count,
            "asin": normalized_asin,
            "task_id": task_id,
            "report_url": (
                f"https://www.sellersprite.com/v3/ai-report?id={task_id}&from=history"
            ),
            "output": str(destination),
            **summary,
        }
    finally:
        # 仅断开 Playwright，保留用户浏览器和待恢复任务页。
        runtime.stop()


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="生成卖家精灵 AI 找竞品报告并导出 Excel"
    )
    parser.add_argument("--asin", required=True, help="单个 B0 开头的 10 位 ASIN")
    parser.add_argument("--site", default=DEFAULT_SITE, type=normalize_site_code, choices=SITE_LABELS)
    parser.add_argument(
        "--competitor-count",
        type=int,
        default=DEFAULT_COMPETITOR_COUNT,
        choices=COMPETITOR_COUNTS,
        help="AI 找竞品数量档位，默认 %(default)s 个",
    )
    parser.add_argument(
        "--timeout", type=float, default=900, help="等待报告完成的秒数"
    )
    parser.add_argument(
        "--output-dir",
        type=Path,
        default=SKILL_ROOT / "outputs" / "ai-competitor",
    )
    parser.add_argument(
        "--prepare-only",
        action="store_true",
        help="只填写并核对表单，不提交、不消耗额度",
    )
    parser.add_argument(
        "--task-id",
        default="",
        help="续跑已有报告任务并导出，避免重新生成",
    )
    args = parser.parse_args(argv)

    asin = normalize_asin(args.asin)
    destination = output_path(args.output_dir, args.site.upper(), asin)
    try:
        result = run(
            asin=asin,
            site=args.site,
            competitor_count=args.competitor_count,
            timeout=args.timeout,
            destination=destination,
            prepare_only=args.prepare_only,
            existing_task_id=args.task_id.strip() or None,
        )
    except Exception as exc:
        print(f"AI 找竞品流程失败：{exc}", file=sys.stderr)
        return 1

    for key, value in result.items():
        print(f"{key}: {value}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
