"""记录本批关键词缺项，让中间阶段继续，最终交付仍执行完整验收。"""
from __future__ import annotations

import hashlib
import json
import re
from pathlib import Path


CONSECUTIVE_FAILURE_LIMIT = 3
TREND_FIELDS = {'搜索趋势', '趋势旺季', '淡季月搜索量', '旺季月搜索量', '旺季竞价'}


def keyword_key(value: object) -> str:
    first_line = str(value or '').strip().splitlines()
    return re.sub(r'\s*[（(][^（）()]*[）)]\s*$', '', first_line[0] if first_line else '').strip().casefold()


def file_sha(path: Path) -> str:
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


def status_path(workbook: Path) -> Path:
    workbook = Path(workbook)
    return workbook.parent / '.workflow-state' / 'keyword-status' / f'{workbook.stem}.json'


def missing_fields(result: dict) -> set[str]:
    """采集失败保留缺失语义，和平台明确返回的0或暂无有效历史分开。"""
    fields = set()
    if result.get('trendStatus') != 'success':
        fields.update(TREND_FIELDS)
    if result.get('ppcStatus') in {'not_available', 'failed'} and result.get('ppcError'):
        fields.add('旺季竞价')
    if result.get('amazonResultStatus') != 'success':
        fields.add('站内结果呈现')
    return fields


def write_status(workbook: Path, payload: dict, *, previous_workbook: Path | None = None) -> Path:
    """状态绑定实际工作簿字节，不能将旧批次失败清单用于放行其它文件。"""
    results = {}
    if previous_workbook and status_path(previous_workbook).is_file():
        previous = json.loads(status_path(previous_workbook).read_text(encoding='utf-8'))
        if (previous.get('schema') != 'keyword-status.v1'
                or previous.get('workbook_sha256') != file_sha(previous_workbook)
                or previous.get('site') != payload.get('site')):
            raise ValueError('补跑来源的关键词状态、指纹或站点不一致')
        results.update({keyword_key(item['keyword']): item for item in previous['results']})
    for item in payload.get('results', []):
        results[keyword_key(item['keyword'])] = {key: item.get(key) for key in (
            'keyword', 'status', 'trendStatus', 'trendError', 'ppcStatus', 'ppcError',
            'amazonResultStatus', 'amazonResultError', 'error', 'halted', 'attempts',
        )}
    record = {'schema': 'keyword-status.v1', 'workbook_sha256': file_sha(workbook),
              'halted': bool(payload.get('halted')) or any(item.get('halted') for item in results.values()),
              'haltReason': payload.get('haltReason', ''),
              'site': payload.get('site'), 'results': list(results.values())}
    path = status_path(workbook)
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(record, ensure_ascii=False, indent=2), encoding='utf-8')
    return path


def read_gaps(workbook: Path, path: Path) -> dict[str, set[str]]:
    """仅普通单词失败可供阶段继续；连续失败、未尝试及人工验证均不放行。"""
    record = json.loads(Path(path).read_text(encoding='utf-8'))
    if record.get('schema') != 'keyword-status.v1' or record.get('workbook_sha256') != file_sha(workbook):
        raise ValueError('关键词状态与当前工作簿指纹不一致')
    if record.get('halted') or not isinstance(record.get('results'), list) or not record['results']:
        raise ValueError('关键词任务已暂停或缺少逐词执行记录')
    gaps, seen, consecutive = {}, set(), 0
    for item in record['results']:
        keyword = keyword_key(item.get('keyword'))
        if not keyword or keyword in seen or item.get('halted') or item.get('status') not in {'success', 'partial', 'failed'}:
            raise ValueError('关键词执行记录为空、重复、未尝试或需要人工处理')
        seen.add(keyword)
        fields = missing_fields(item)
        if fields:
            if not any(item.get(key) for key in ('error', 'trendError', 'ppcError', 'amazonResultError')):
                raise ValueError('关键词缺项没有实际采集失败记录')
            if item.get('status') == 'success':
                raise ValueError('关键词缺项被错误标记为成功')
            gaps[keyword] = fields
        consecutive = consecutive + 1 if fields else 0
        if consecutive >= CONSECUTIVE_FAILURE_LIMIT:
            raise ValueError('关键词连续失败已达到暂停阈值')
    return gaps


def copy_status(source: Path, destination: Path) -> Path | None:
    """上层原样复制工作簿时一起传递状态；不生成没有证据的缺项许可。"""
    origin = status_path(source)
    if not origin.exists():
        return None
    if file_sha(source) != file_sha(destination):
        raise ValueError('工作簿发生变化，不能原样迁移关键词状态')
    target = status_path(destination)
    target.parent.mkdir(parents=True, exist_ok=True)
    if origin.resolve() != target.resolve():
        target.write_bytes(origin.read_bytes())
    return target
