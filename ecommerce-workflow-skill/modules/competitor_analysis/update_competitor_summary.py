"""在原竞品总评基础上做增量替换和补充建议，避免整段重写。"""
from __future__ import annotations

import argparse
import json
from pathlib import Path
import re
import sys

from openpyxl import load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))


SUMMARY_LABEL = '总结及改进方式'


def summary_cell(sheet):
    """按标签及其合并区找到总评正文单元格。"""
    matches = [
        sheet.cell(row, column)
        for row in range(1, sheet.max_row + 1)
        for column in (1, 2)
        if str(sheet.cell(row, column).value or '').strip() == SUMMARY_LABEL
    ]
    if len(matches) != 1:
        raise ValueError('竞品分析页必须有一个“总结及改进方式”标签')
    label = matches[0]
    label_area = next((area for area in sheet.merged_cells.ranges if label.coordinate in area), None)
    start_column = label.column + 1 if label_area is None else label_area.max_col + 1
    candidate = sheet.cell(label.row, start_column)
    summary_area = next((area for area in sheet.merged_cells.ranges if candidate.coordinate in area), None)
    if summary_area is None:
        raise ValueError('总评正文必须位于标签右侧的独立合并区')
    if summary_area.min_row != summary_area.max_row or summary_area.min_col != start_column:
        raise ValueError('总评正文合并区范围异常')
    return sheet[summary_area.coord.split(':')[0]]


def validate_text(value, field):
    if not isinstance(value, str) or not value.strip():
        raise ValueError(f'{field}必须是非空文字')
    return value.strip()


def validate_actions(actions):
    """仅接受显式替换和追加建议，拒绝未定义操作。"""
    if not isinstance(actions, dict) or set(actions) - {'replacements', 'append_improvements'}:
        raise ValueError('增量规则只能包含 replacements 和 append_improvements')
    replacements = actions.get('replacements', [])
    additions = actions.get('append_improvements', [])
    if not isinstance(replacements, list) or not isinstance(additions, list):
        raise ValueError('replacements 和 append_improvements 必须是数组')
    cleaned_replacements = []
    for index, item in enumerate(replacements, 1):
        if not isinstance(item, dict) or set(item) != {'old', 'new'}:
            raise ValueError(f'第{index}项替换必须只含 old 和 new')
        old = validate_text(item['old'], f'第{index}项 old')
        new = validate_text(item['new'], f'第{index}项 new')
        if old == new:
            raise ValueError(f'第{index}项替换前后相同')
        cleaned_replacements.append({'old': old, 'new': new})
    cleaned_additions = [validate_text(value, f'第{index}条追加建议')
                         for index, value in enumerate(additions, 1)]
    return {'replacements': cleaned_replacements, 'append_improvements': cleaned_additions}


def _split_summary(text):
    match = re.fullmatch(
        r'总结[ \t]*[:：][ \t]*(?P<overview>[^\n]+)\n'
        r'改进方式[ \t]*[:：][ \t]*\n?(?P<actions>[\s\S]+)',
        text.strip(),
    )
    if not match or not match['overview'].strip():
        raise ValueError('当前总评不是“总结：正文”及“改进方式：编号建议”结构')
    action_lines = [line.rstrip() for line in match['actions'].strip().splitlines() if line.strip()]
    numbered = []
    for line in action_lines:
        item = re.fullmatch(r'\s*(\d+)[.、]\s*(.+)', line)
        if not item:
            raise ValueError('当前改进方式必须全部是编号条目')
        numbered.append((int(item.group(1)), item.group(2).strip()))
    if not numbered:
        raise ValueError('当前改进方式至少需要一条编号建议')
    return match['overview'].strip(), numbered


def apply_actions(text, actions):
    """在现有文本上逐项替换，并在末尾为未提及建议续编号。"""
    rules = validate_actions(actions)
    value = str(text or '')
    for item in rules['replacements']:
        count = value.count(item['old'])
        if count != 1:
            raise ValueError(f'替换原文必须恰好出现一次，实际{count}次：{item["old"]}')
        value = value.replace(item['old'], item['new'], 1)
    overview, improvements = _split_summary(value)
    existing = {item for _, item in improvements}
    next_number = max(number for number, _ in improvements) + 1
    for offset, addition in enumerate(rules['append_improvements']):
        if addition in existing:
            raise ValueError(f'改进建议已经存在：{addition}')
        improvements.append((next_number + offset, addition))
        existing.add(addition)
    return (
        f'总结：{overview}\n改进方式：\n'
        + '\n'.join(f'{number}. {text}' for number, text in improvements)
    )


def update_summary(workbook, output, actions, sheet_name=None):
    """另存新文件，只改总评文字并核验样式、合并和行高未变化。"""
    workbook, output = Path(workbook), Path(output)
    if output.exists() or output.resolve() == workbook.resolve():
        raise ValueError('输出必须是尚不存在的独立工作簿')
    book = load_workbook(workbook, rich_text=True)
    try:
        sheets = [sheet for sheet in book if sheet.title.endswith('竞品分析')]
        if sheet_name:
            sheets = [sheet for sheet in sheets if sheet.title == sheet_name]
        if len(sheets) != 1:
            raise ValueError('必须有唯一的竞品分析页；多个时用 --sheet 指定')
        sheet = sheets[0]
        cell = summary_cell(sheet)
        sheet_title, coordinate = sheet.title, cell.coordinate
        before = {
            'style': cell._style,
            'row_height': sheet.row_dimensions[cell.row].height,
            'merged': {str(area) for area in sheet.merged_cells.ranges},
        }
        updated = apply_actions(cell.value, actions)
        cell.value = updated
        if cell._style != before['style']:
            raise ValueError('总评样式发生变化')
        if sheet.row_dimensions[cell.row].height != before['row_height']:
            raise ValueError('总评行高发生变化')
        if {str(area) for area in sheet.merged_cells.ranges} != before['merged']:
            raise ValueError('总评合并区域发生变化')
        book.save(output)
    finally:
        book.close()
    return {'output': str(output.resolve()), 'sheet': sheet_title, 'cell': coordinate,
            'summary': updated}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--workbook', type=Path, required=True)
    parser.add_argument('--output', type=Path, required=True)
    parser.add_argument('--actions', type=Path, required=True)
    parser.add_argument('--sheet')
    args = parser.parse_args()
    actions = json.loads(args.actions.read_text(encoding='utf-8-sig'))
    print(json.dumps(update_summary(args.workbook, args.output, actions, args.sheet),
                     ensure_ascii=False))


if __name__ == '__main__':
    main()
