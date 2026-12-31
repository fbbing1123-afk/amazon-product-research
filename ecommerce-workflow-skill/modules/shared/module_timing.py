"""按调研表模块记录真实时间，跨进程汇总并保留重试历史。"""
from __future__ import annotations

from contextlib import contextmanager
import csv
from datetime import datetime, timezone
from functools import wraps
import io
import json
import os
from pathlib import Path
import uuid

from shared.runtime_monitor import _process_write_lock


TIMING_DIR_ENV = 'ECOMMERCE_RESEARCH_TIMING_DIR'
TIMING_PARENT_ENV = 'ECOMMERCE_RESEARCH_TIMING_PARENT'
PROCESS_TOKEN = uuid.uuid4().hex
MODULES = {
    'preparation': '数据源准备',
    'keywords': '1. 关键词搜索量及趋势',
    'categories': '2. 其他平台大类及细分类目节点',
    'market': '3. 市场数据分析',
    'competitors': '4. 竞品分析',
    'delivery': '最终验收与图片嵌入',
}
STAGE_TIMINGS = {
    'source_images': ('preparation', '数据源图片检查与补齐'),
    'keyword_research': ('keywords', '关键词反查、搜索量及趋势'),
    'category_layout': ('categories', '类目节点与布局'),
    'review_download': ('competitors', '评论下载与同页预取'),
    'market_research': ('market', '市场指标与图表'),
    'competitor_basics': ('competitors', '竞品基础、规格与中文卖点'),
    'review_analysis': ('competitors', '评论优缺点分析与回填'),
    'market_narrative': ('market', '市场文字分析与总结'),
    'final': ('delivery', '完整验收与单元格图片嵌入'),
}
SCRIPT_TIMINGS = {
    'keyword_research': ('keywords', '关键词调研与验收'),
    'keyword_backfill': ('keywords', '关键词反查与回填'),
    'keyword_trends': ('keywords', '关键词搜索量及趋势'),
    'category_research': ('categories', '类目调研与验收'),
    'product_research': ('categories', '类目调研与验收'),
    'market_analysis': ('market', '市场分析与验收'),
    'review_research': ('competitors', '评论调研与验收'),
}
STATUS = {'running': '进行中', 'waiting_ai': '待办处理中', 'succeeded': '已完成',
          'failed': '失败待恢复', 'interrupted': '已中断', 'partial': '部分计时缺失'}


def utc_now():
    return datetime.now(timezone.utc)


def atomic_text(path, text):
    temporary = path.with_name(path.name + '.tmp')
    temporary.write_text(text, encoding='utf-8', newline='')
    temporary.replace(path)


def seconds_text(value):
    if value is None:
        return '未记录开始时间'
    seconds = max(0, round(value))
    hours, seconds = divmod(seconds, 3600)
    minutes, seconds = divmod(seconds, 60)
    return f'{hours}小时{minutes}分{seconds}秒'


def union_seconds(intervals):
    """父子功能或并行步骤取时间区间并集，防止重复累计。"""
    total, last = 0.0, None
    for start, end in sorted(intervals):
        end = max(start, end)
        total += max(0.0, (end - max(start, last or start)).total_seconds())
        last = max(last or end, end)
    return round(total, 3)


def local_text(value):
    return datetime.fromisoformat(value).astimezone().strftime('%Y-%m-%d %H:%M:%S %z') if value else '—'


class ModuleTimer:
    def __init__(self, directory, *, clock=None):
        self.directory = Path(directory).resolve()
        self.clock = clock or utc_now
        self.state_path = self.directory / 'module-timing.json'

    @property
    def paths(self):
        return {name: str(self.directory / filename) for name, filename in (
            ('json', 'module-timing.json'), ('markdown', '模块耗时.md'), ('csv', '模块耗时.csv'))}

    def load(self):
        if not self.state_path.exists():
            return {'schema': 'research-module-timing.v1', 'steps': {}, 'history': []}
        state = json.loads(self.state_path.read_text(encoding='utf-8-sig'))
        if state.get('schema') != 'research-module-timing.v1':
            raise ValueError('不支持的模块计时记录版本')
        return state

    @contextmanager
    def locked(self):
        self.directory.mkdir(parents=True, exist_ok=True)
        with _process_write_lock(str(self.state_path), None):
            yield

    def begin(self, key, module, label, *, status='running', restart=False):
        if module not in MODULES:
            raise ValueError(f'未知调研计时模块 {module}')
        with self.locked():
            state = self.load()
            step = state['steps'].get(key)
            if step and step['sessions'][-1].get('finished_at') is None:
                if restart and step['sessions'][-1].get('owner') != PROCESS_TOKEN:
                    # 进程被终止时无真实终点，保留至恢复时刻的跨度并单独标记。
                    step['sessions'][-1].update(finished_at=self.clock().isoformat(), status='interrupted')
                else:
                    step['status'] = status
                    self._save(state)
                    return False
            if step and step['status'] == 'succeeded' and not restart:
                return False
            step = state['steps'].setdefault(key, {'module': module, 'label': label, 'sessions': []})
            step.update(module=module, label=label, status=status)
            step['sessions'].append({'started_at': self.clock().isoformat(), 'finished_at': None, 'owner': PROCESS_TOKEN})
            self._save(state)
            return True

    def finish(self, key, module=None, label=None, *, status='succeeded', only_running=False):
        with self.locked():
            state = self.load()
            step = state['steps'].get(key)
            active = step and step['sessions'][-1].get('finished_at') is None
            if not active:
                if only_running or (step and step['status'] == 'succeeded'):
                    return
                # 旧批次或直接导入成果没有开始事件，明确保留缺失，不倒推时间。
                if step is None:
                    step = state['steps'].setdefault(key, {'module': module, 'label': label, 'sessions': []})
                step['sessions'].append({'started_at': None, 'finished_at': None})
            step['sessions'][-1].update(finished_at=self.clock().isoformat(), status=status)
            step['status'] = status
            if status == 'succeeded':
                for child_key, child in state['steps'].items():
                    if child_key.startswith(key + '.') and child['sessions'][-1].get('finished_at') is None:
                        child['sessions'][-1].update(finished_at=self.clock().isoformat(), status='interrupted')
                        child['status'] = 'interrupted'
            self._save(state)

    def fail_running(self, prefix):
        with self.locked():
            state = self.load()
            for key, step in state['steps'].items():
                if key.startswith(prefix) and step['sessions'][-1].get('finished_at') is None:
                    step['sessions'][-1].update(finished_at=self.clock().isoformat(), status='failed')
                    step['status'] = 'failed'
            self._save(state)

    def reset(self, keys, reason):
        with self.locked():
            state = self.load()
            removed = {key: step for key, step in state['steps'].items()
                       if any(key == prefix or key.startswith(prefix + '.') for prefix in keys)}
            if removed:
                state['history'].append({'reset_at': self.clock().isoformat(), 'reason': reason, 'steps': removed})
                for key in removed:
                    del state['steps'][key]
            self._save(state)

    @contextmanager
    def measure(self, key, module, label):
        opened = self.begin(key, module, label, restart=True)
        try:
            yield
        except BaseException:
            if opened:
                self.finish(key, status='failed')
            raise
        else:
            if opened:
                self.finish(key)

    def summary(self, state=None):
        state = state if state is not None else self.load()
        current = self.clock()

        def summarize(steps):
            sessions = [session for step in steps for session in step['sessions']]
            starts = [s['started_at'] for s in sessions if s.get('started_at')]
            ends = [s['finished_at'] for s in sessions if s.get('finished_at')]
            active = any(not s.get('finished_at') for s in sessions)
            intervals = [(datetime.fromisoformat(s['started_at']),
                          datetime.fromisoformat(s['finished_at']) if s.get('finished_at') else current)
                         for s in sessions if s.get('started_at')]
            missing = any(not s.get('started_at') for s in sessions)
            statuses = {s['status'] for s in steps}
            status = next((v for v in ('running', 'waiting_ai', 'failed', 'interrupted') if v in statuses), 'succeeded')
            return {'started_at': min(starts) if starts else None,
                    'finished_at': None if active else (max(ends) if ends else None),
                    'duration_seconds': union_seconds(intervals) if starts else None,
                    'status': status, 'missing_start': missing, 'sessions': len(sessions),
                    'intervals': intervals}

        details = []
        for key, step in state['steps'].items():
            details.append({'key': key, 'module': MODULES[step['module']], 'label': step['label'],
                            **summarize([step])})
        # 父阶段验收通过代表已恢复成功，旧子命令的失败仍保留在明细供排查。
        effective = []
        for key, step in state['steps'].items():
            recovered = any(key.startswith(parent + '.') and owner['status'] == 'succeeded'
                            for parent, owner in state['steps'].items())
            effective.append(dict(step, status='succeeded' if recovered else step['status']))
        modules = [{'module': title, 'label': title, **summarize(steps)} for code, title in MODULES.items()
                   if (steps := [s for s in effective if s['module'] == code])]
        total = summarize(effective)
        if total['started_at']:
            end = datetime.fromisoformat(total['finished_at']) if total['finished_at'] else current
            total['span_seconds'] = max(0, (end - datetime.fromisoformat(total['started_at'])).total_seconds())
        else:
            total['span_seconds'] = None
        # 内部区间只用于计算，不写入面向调用方的JSON。
        for row in [*details, *modules, total]:
            row.pop('intervals')
        return {'updated_at': current.isoformat(), 'modules': modules, 'details': details, 'total': total}

    def _save(self, state):
        state['summary'] = self.summary(state)
        atomic_text(self.state_path, json.dumps(state, ensure_ascii=False, indent=2))
        self._reports(state['summary'])

    def export(self):
        return self.result()['timing_reports']

    def result(self):
        """返回同一次快照的计时数值和文件路径，供完成回复直接展示。"""
        with self.locked():
            state = self.load()
            self._save(state)
            return {'timing_reports': self.paths, 'timing_summary': state['summary']}

    def _reports(self, summary):
        headers = ['类型', '调研模块', '功能', '开始时间', '结束时间', '时长', '秒数', '状态', '记录段数']
        rows = []
        for kind, records in (('模块汇总', summary['modules']), ('功能明细', summary['details'])):
            for r in records:
                duration = seconds_text(r['duration_seconds'])
                if r['missing_start'] and r['duration_seconds'] is not None:
                    duration += '（部分计时缺失）'
                rows.append([kind, r['module'], r['label'], local_text(r['started_at']),
                             local_text(r['finished_at']), duration, r['duration_seconds'],
                             STATUS.get(r['status'], r['status']), r['sessions']])
        output = io.StringIO(newline='')
        writer = csv.writer(output)
        writer.writerow(headers)
        writer.writerows(rows)
        atomic_text(self.directory / '模块耗时.csv', '\ufeff' + output.getvalue())
        total = summary['total']
        lines = ['# 调研模块耗时', '', '时间显示本机时区，保留日期和UTC偏移。', '',
                 '耗时包括模块内采集、下载等待、AI分析及待办等待。失败后至重新启动的间隔不计入耗时。',
                 '重试分段累计，并行功能及父子步骤按时间区间并集计算。整轮起止跨度包含模块间暂停。',
                 '进程意外退出且未留下结束事件时，未闭合记录计至恢复时刻，并在原记录标记已中断。',
                 '旧批次或直接导入缺少开始事件时明确标缺失。此表只说明计时，不替代成果验收。', '',
                 f"整轮起止跨度为 {seconds_text(total['span_seconds'])}，已记录区间合计为 {seconds_text(total['duration_seconds'])}。", '']
        for kind in ('模块汇总', '功能明细'):
            lines += [f'## {kind}', '', '| 模块 | 功能 | 开始时间 | 结束时间 | 时长 | 状态 |',
                      '| --- | --- | --- | --- | --- | --- |']
            for row in rows:
                if row[0] == kind:
                    lines.append('| ' + ' | '.join(str(v).replace('|', '\\|') for v in [*row[1:6], row[7]]) + ' |')
            lines.append('')
        atomic_text(self.directory / '模块耗时.md', '\n'.join(lines))


@contextmanager
def timing_environment(directory):
    """独立入口建立计时目录，子进程沿用统一入口传入的目录。"""
    previous = os.environ.get(TIMING_DIR_ENV)
    timer = ModuleTimer(previous or directory)
    os.environ[TIMING_DIR_ENV] = str(timer.directory)
    try:
        yield timer
    except BaseException:
        timer.fail_running(os.environ.get(TIMING_PARENT_ENV, 'standalone') + '.')
        raise
    finally:
        try:
            timer.export()
        finally:
            if previous is None:
                os.environ.pop(TIMING_DIR_ENV, None)
            else:
                os.environ[TIMING_DIR_ENV] = previous


def timed_function(key, module, label):
    def decorate(function):
        @wraps(function)
        def wrapped(*args, **kwargs):
            directory = os.environ.get(TIMING_DIR_ENV)
            if not directory:
                return function(*args, **kwargs)
            parent = os.environ.get(TIMING_PARENT_ENV, 'standalone')
            with ModuleTimer(directory).measure(f'{parent}.function.{key}', module, label):
                return function(*args, **kwargs)
        return wrapped
    return decorate
