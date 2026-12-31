"""对已完成批次独立运行成品显示检查，不重启调研或改写原批次。"""
import argparse
import json
from pathlib import Path
import sys

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'modules'))

from shared.display_check import prepare_check, confirm_review, review_task
from shared.module_timing import ModuleTimer
from shared.research_workflow import Workflow, run_lock, read_json, write_json, sha


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--run-dir', required=True, type=Path)
    parser.add_argument('--output-dir', required=True, type=Path)
    parser.add_argument('--display-review', type=Path)
    args = parser.parse_args()
    directory = args.output_dir.resolve()
    if directory == args.run_dir.resolve():
        raise ValueError('独立检查需使用单独的输出目录')
    flow = Workflow(args.run_dir)
    state = flow.state
    final = state['stages']['final']
    if final['status'] != 'succeeded':
        raise ValueError('尚无已验收的嵌图成品')
    report = Path(final['workbook'])
    if sha(report) != final['files'][str(report)]:
        raise ValueError('嵌图成品已改变')
    timer = ModuleTimer(directory)
    with run_lock(directory):
        checkpoint = directory / 'check.json'
        if args.display_review:
            plan = read_json(checkpoint)
            if plan['status'] != 'waiting_ai' or plan['workbook'] != str(report):
                raise ValueError('当前待办与指定成品不符')
            passed = confirm_review(plan, read_json(args.display_review), timer)
            code = 0 if passed else 1
        else:
            if checkpoint.exists():
                raise ValueError('此目录已有预览，请交回检查结果或用新目录重验')
            # 老批次从上一阶段定位嵌图前文件，兼容统一站点标题时产生的中间副本。
            previous = list(state['stages'].values())[-2]
            baseline = report.parent / 'report-site.xlsx'
            before = Path(final.get('floating') or (baseline if baseline.exists() else previous['workbook']))
            manifest = report.parent / 'embedding.json'
            for path in (before, manifest):
                expected = final['files'].get(str(path)) or previous['files'].get(str(path))
                if expected and sha(path) != expected:
                    raise ValueError(f'快检依据已变化 {path.name}')
            plan = prepare_check(report, before, state['scope'], read_json(manifest), directory, timer)
            code = 2
        write_json(checkpoint, plan)
        if code:
            task = review_task(plan)
            task['completion'] = task['completion'].replace('run --display-review', 'check_display.py 使用原目录参数和 --display-review')
            write_json(directory / 'next-task.json', task)
        else:
            (directory / 'next-task.json').unlink(missing_ok=True)
        print(json.dumps({'check': plan, **timer.result()}, ensure_ascii=False, indent=2))
        return code


if __name__ == '__main__':
    raise SystemExit(main())
