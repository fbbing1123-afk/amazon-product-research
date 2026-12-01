from __future__ import annotations

from pathlib import Path

from shared.subprocess_runner import run_command
from shared.keyword_recovery import status_path

from .config import BROWSER_STATE_DIR, DEFAULT_PREFIX, MODULE_DIR, SCRIPT_PATH


def run_keyword_trends(
    *,
    source: Path,
    name: str,
    output_dir: Path,
    python_exe: str,
    prefix: str = DEFAULT_PREFIX,
    skip_screenshot: bool = False,
    keep_run_artifacts: bool = False,
    debug_port: int | None = None,
    use_existing_browser: bool = True,
    site: str = "US",
    amazon_postal_code: str | None = None,
    ppc_bid_mode: str = "latest-week",
) -> dict[str, Path]:
    print("[keyword_trends] start")
    output_dir = output_dir.resolve()
    output_path = output_dir / f"{name}_with_keyword_trends.xlsx"
    cache_dir = output_dir / 'keyword-trends'
    cache_dir.mkdir(parents=True, exist_ok=True)
    command: list[str | Path] = [
        python_exe,
        "-u",
        SCRIPT_PATH,
        "--excel",
        source,
        "--output",
        output_path,
        "--project-dir",
        cache_dir,
        "--browser-state-dir",
        BROWSER_STATE_DIR,
        "--prefix",
        prefix,
        "--site",
        site,
        "--ppc-bid-mode",
        ppc_bid_mode,
    ]
    if amazon_postal_code:
        command.extend(["--amazon-postal-code", amazon_postal_code])
    if debug_port is not None:
        command.extend(["--debug-port", str(debug_port)])
    if use_existing_browser:
        command.append("--use-existing-browser")
    if skip_screenshot:
        command.append("--skip-screenshot")
    if keep_run_artifacts:
        command.append("--keep-run-artifacts")

    run_command(
        "keyword_trends.generate",
        command,
        cwd=MODULE_DIR,
        # 本批独立缓存的变化代表关键词有新进展，不复用其它产品的同名图片。
        watch_paths=(cache_dir,),
    )

    results = {
        "keyword_trends_report": output_path,
        "current_workbook": output_path,
    }
    if status_path(output_path).is_file():
        results['keyword_status'] = status_path(output_path)
    return results

