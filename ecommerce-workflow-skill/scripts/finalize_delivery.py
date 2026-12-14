from __future__ import annotations

import argparse
import sys
import tempfile
from pathlib import Path


MODULES_DIR = Path(__file__).resolve().parents[1] / "modules"
if str(MODULES_DIR) not in sys.path:
    sys.path.insert(0, str(MODULES_DIR))

from shared.cell_image_embedding import embed_final_images
from shared.image_conversion import make_wps_embedded_version
from shared.quality_gates import validate_final_package
from shared.review_completion import load_analyses
from shared.report_site import normalize_competitor_title


def main() -> int:
    parser = argparse.ArgumentParser(
        description="生成最终 WPS 工作簿并强制执行完整交付门禁。"
    )
    parser.add_argument("--original", type=Path, required=True)
    parser.add_argument("--floating-workbook", type=Path, required=True)
    parser.add_argument("--output", type=Path, required=True)
    parser.add_argument("--temp-output", type=Path)
    parser.add_argument(
        "--embed-extra-sheet",
        action="append",
        default=[],
        help="需要转换为 WPS 单元格图片的工作表，可重复传入。",
    )
    parser.add_argument(
        "--allow-evaluation",
        action="store_true",
        help="兼容旧参数；现在默认强制验收评价及评论来源。",
    )
    parser.add_argument('--skip-evaluation', action='store_true', help='用户明确跳过评价时使用，评价区域必须为空')
    parser.add_argument('--analyses', type=Path, nargs='+', help='本批全部已校验评价JSON，完整报告必需')
    parser.add_argument('--site',help='用户指定站点，优先于源链接并同步竞品标题')
    args = parser.parse_args()
    if args.allow_evaluation and args.skip_evaluation:
        parser.error('--allow-evaluation 与 --skip-evaluation 不能同时使用')
    analyses = load_analyses(args.analyses) if args.analyses else None
    args.output.parent.mkdir(parents=True,exist_ok=True)
    with tempfile.TemporaryDirectory(dir=args.output.parent) as temporary:
        result=normalize_competitor_title(args.floating_workbook,Path(temporary)/'site.xlsx',args.site)
        args.floating_workbook=Path(result['workbook'])
        return finalize(args,analyses)


def finalize(args,analyses):
    """在已修正本批标题的独立工作副本上执行原有门禁和嵌图。"""
    # 先验收浮动检查点，缺评价或来源时不能先生成貌似完整的交付文件。
    validate_final_package(args.floating_workbook, require_evaluation_blank=args.skip_evaluation,
                           template_path=args.original, review_analyses=analyses,site=args.site)
    if args.temp_output or args.embed_extra_sheet:
        # 显式历史参数保留原恢复能力，当前统一入口不走这条分支。
        make_wps_embedded_version(
            original=args.original, floating_workbook=args.floating_workbook, output=args.output,
            temp_output=args.temp_output or args.output.with_name(args.output.stem + '_temp.xlsx'),
            embed_extra_sheets=set(args.embed_extra_sheet))
    else:
        embed_final_images(args.floating_workbook, args.output)
    reports = validate_final_package(
        args.output,
        require_evaluation_blank=args.skip_evaluation,
        template_path=args.original,
        review_analyses=analyses,
        site=args.site,
    )
    for report in reports:
        print(report.as_dict())
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
