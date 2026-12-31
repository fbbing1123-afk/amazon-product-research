"""统一安排当前独立模块，记录真实执行及检查点；语义任务交回当前AI。"""
from __future__ import annotations

import argparse
from contextlib import contextmanager
from datetime import datetime, timezone
import hashlib
import json
import os
from pathlib import Path
import shutil
import subprocess
import sys
import time
import uuid

from openpyxl import load_workbook

from shared import quality_gates as gates
from shared.asin_collection_links import infer_workbook_site, source_sheet
from shared.marketplaces import get_marketplace
from shared.review_completion import load_analyses
from shared.keyword_recovery import status_path, read_gaps
from shared.process_control import terminate_command_tree
from shared.module_timing import ModuleTimer, STAGE_TIMINGS, TIMING_DIR_ENV, TIMING_PARENT_ENV


ROOT = Path(__file__).resolve().parents[2]
STAGES = ('source_images', 'keyword_research', 'category_layout', 'review_download', 'market_research',
          'competitor_basics', 'review_analysis', 'market_narrative', 'final')
SCOPES = {
    'full': STAGES,
    'market': ('source_images', 'keyword_research', 'category_layout', 'market_research', 'market_narrative', 'final'),
    'keywords': ('keyword_research', 'final'),
    'reviews': ('review_download', 'review_analysis', 'final'),
    'competitor': ('review_download', 'competitor_basics', 'review_analysis', 'final'),
}
DOCS = {
    'source_images': 'docs/source_images.md',
    'keyword_research': 'docs/runtime_operations.md',
    'category_layout': 'docs/market_research_category_section_rules.md',
    'review_download': 'docs/review_prefetch.md',
    'market_research': 'docs/new_workflow_trial.md',
    'competitor_basics': 'modules/competitor_analysis/workflow.md',
    'review_analysis': 'docs/sellersprite_review_analysis.md',
    'market_narrative': 'docs/market_narrative.md',
    'final': 'docs/delivery_checks.md',
}


def now():
    return datetime.now(timezone.utc).isoformat()


def sha(path):
    with Path(path).open('rb') as handle:
        return hashlib.file_digest(handle, 'sha256').hexdigest()


def read_json(path):
    return json.loads(Path(path).read_text(encoding='utf-8-sig'))


def write_json(path, value):
    """同目录原子替换，意外退出时保留上一次完整进度。"""
    path = Path(path)
    temporary = path.with_name(path.name + '.tmp')
    temporary.write_text(json.dumps(value, ensure_ascii=False, indent=2), encoding='utf-8')
    temporary.replace(path)


@contextmanager
def run_lock(directory):
    """进程结束后由系统释放文件锁，禁止两个客户端同时写同一批次。"""
    directory = Path(directory)
    directory.mkdir(parents=True, exist_ok=True)
    with (directory / 'workflow.lock').open('a+b') as handle:
        handle.seek(0, 2)
        if handle.tell() == 0:
            handle.write(b'0')
            handle.flush()
        handle.seek(0)
        try:
            if os.name == 'nt':
                import msvcrt
                msvcrt.locking(handle.fileno(), msvcrt.LK_NBLCK, 1)
            else:
                import fcntl
                fcntl.flock(handle, fcntl.LOCK_EX | fcntl.LOCK_NB)
        except OSError as error:
            raise ValueError('本批次已有执行进程，请等待其结束') from error
        try:
            yield
        finally:
            if os.name == 'nt':
                handle.seek(0)
                msvcrt.locking(handle.fileno(), msvcrt.LK_UNLCK, 1)
            else:
                fcntl.flock(handle, fcntl.LOCK_UN)


def workbook_context(path, site=None, *, image_preflight=False):
    """两组ASIN分别保序去重；商品源逐格指纹用于拒绝串批检查点。"""
    from competitor_analysis.populate_basics import competitor_asins
    book = load_workbook(path, rich_text=True)
    try:
        market = next((s for s in book if s.title.strip().endswith('市场调研')), None)
        competitor = next((s for s in book if s.title.strip().endswith('竞品分析')), None)
        keywords = list(dict.fromkeys(gates.ASIN_PATTERN.findall(str(market['A3'].value or '').upper()))) if market else []
        # 市场和关键词范围允许空竞品名单，评论阶段由 new_run 单独核验。
        asins = competitor_asins(competitor, allow_empty=True) if competitor else []
        try:
            source = source_sheet(book)
        except ValueError:
            source = None
        cells = []
        source_asins = set()
        if source is not None:
            from shared.source_images import image_column
            try:
                display_column = image_column(source)
            except ValueError:
                display_column = None
            asin_columns = [c.column for c in source[1] if str(c.value or '').strip().upper() == 'ASIN']
            for row in source:
                for cell in row:
                    if cell.row > 1 and cell.column in asin_columns and gates.ASIN_PATTERN.fullmatch(str(cell.value or '').upper()):
                        source_asins.add(str(cell.value).upper())
                    link = cell.hyperlink.target if cell.hyperlink else ''
                    # 展示图片的载体允许由URL/空格改成嵌图，主图网址等其它源字段仍纳入指纹。
                    if image_preflight and cell.row > 1 and cell.column == display_column:
                        continue
                    # 关键词入口会把原生单元格图片转换为浮动图；图片公式不属于商品业务字段。
                    if cell.data_type == 'f' and 'DISPIMG(' in str(cell.value).upper():
                        continue
                    # Excel重存会把空字符串转成None，两者均为空白，不应误判商品源被修改。
                    if cell.value not in (None, '') or link:
                        cells.append((cell.coordinate, str(cell.value) if cell.value is not None else None, link))
        source_digest = hashlib.sha256(json.dumps(cells, ensure_ascii=False).encode('utf-8')).hexdigest()
        selected_site = get_marketplace(site or infer_workbook_site(book)[0]).code
        return {'keyword_asins': keywords, 'competitor_asins': asins,
                'source_digest': source_digest, 'source_asin_count': len(source_asins), 'site': selected_site}
    finally:
        book.close()


def new_run(source, directory, scope='full', site=None, postal=None):
    source, directory = Path(source).resolve(), Path(directory).resolve()
    if (directory / 'workflow.json').exists():
        raise ValueError('批次已存在，请使用 run 续跑；新批次使用新目录')
    context = workbook_context(source, site, image_preflight=scope in {'full', 'market'})
    required = SCOPES[scope]
    if scope in {'full', 'market'} and not context['source_asin_count']:
        raise ValueError('本批商品数据源为空，不能启动完整市场业务')
    if 'keyword_research' in required and not context['keyword_asins']:
        raise ValueError('市场调研A3没有本批反查ASIN')
    if 'review_download' in required and not context['competitor_asins']:
        raise ValueError('竞品分析页没有本批竞品ASIN')
    from shared.report_delivery import screened_source
    screened = screened_source(directory, source, context['site'])
    snapshot = directory / '00-input.xlsx'
    if snapshot.exists() or source == snapshot:
        raise ValueError('输入快照位置已被占用，请使用新批次目录')
    directory.mkdir(parents=True, exist_ok=True)
    shutil.copyfile(source, snapshot)
    from shared.report_site import normalize_competitor_title
    title_result=normalize_competitor_title(snapshot,directory/'01-site-input.xlsx',context['site'])
    current=Path(title_result['workbook'])
    initial_files = {str(current): sha(current)} if title_result['changed'] else {}
    from shared.source_columns import normalize_source_columns
    columns_result = normalize_source_columns(current, directory/'02-source-columns.xlsx')
    current = Path(columns_result['workbook'])
    if columns_result['changed']:
        initial_files[str(current)] = sha(current)
        # 商品源指纹仍按坐标严格核验，在本批工作副本完成列调整后建立基线。
        context = workbook_context(current, context['site'], image_preflight=scope in {'full', 'market'})
    state = {'schema': 'research-workflow.v1', 'run_id': uuid.uuid4().hex, 'scope': scope,
             'screened_source': screened, 'created_at': now(), 'status': 'pending', 'source': str(source), 'source_sha256': sha(source),
             'snapshot': str(snapshot), 'context': context, 'postal_code': postal or get_marketplace(context['site']).postal_code,
             'current_workbook': str(current), 'python': sys.executable,
             'initial_workbook': str(current), 'initial_files': initial_files,
             'source_image_preflight': scope in {'full', 'market'},
             'stages': {s: {'status': 'pending', 'attempts': []} for s in required}}
    write_json(directory / 'workflow.json', state)
    workflow = Workflow(directory)
    workflow.event('workflow_started', scope=scope, source=str(source), source_sha256=state['source_sha256'], context=context)
    return workflow


def download_sources(result, directory, expected):
    """兼容现有两种下载清单，重读Excel而非信任成功标签或文件名。"""
    from review_research.download_sellersprite_reviews import read_export
    sources = list(result.get('sources', []))
    for filename in result.get('manifests', []):
        path = Path(filename)
        path = path if path.is_absolute() else directory / path
        manifest = read_json(path)
        entries = manifest.get('reviews')
        if isinstance(entries, dict):
            entries = list(entries.values())
        else:
            entries = manifest.get('products', [])
        # 允许按顺序合并定点恢复清单，后续文件替换同商品的失败记录。
        by_asin = {r['asin']: r for r in sources}
        for entry in entries:
            entry = dict(entry)
            if entry.get('source_file'):
                source = Path(entry['source_file'])
                entry['source_file'] = str(source if source.is_absolute() else path.parent / source)
            by_asin[entry['asin']] = entry
        sources = list(by_asin.values())
    by_asin = {r['asin']: r for r in sources}
    if len(by_asin) != len(sources) or set(by_asin) != set(expected):
        raise ValueError('评论来源与本批竞品不一一对应，存在缺失、重复或其它商品')
    checked = []
    for asin in expected:
        entry = by_asin[asin]
        if entry.get('status', 'downloaded') not in {'downloaded', 'imported', 'incomplete_translation', 'no_public_reviews', 'no_download_entry'}:
            raise ValueError(f'{asin} 尚未完成下载：{entry.get("status")}')
        path = Path(entry['source_file'])
        path = path if path.is_absolute() else directory / path
        payload = read_export(path, asin)
        if entry.get('status') == 'no_public_reviews' and payload.get('review_availability') != 'no_public_reviews':
            raise ValueError(f'{asin} 没有有效零评论页面证据')
        if entry.get('status') == 'no_download_entry' and payload.get('review_availability') != 'no_download_entry':
            raise ValueError(f'{asin} 没有有效插件无评论下载入口记录')
        if not payload['review_count'] and payload.get('review_availability') not in ('no_public_reviews', 'no_download_entry'):
            raise ValueError(f'{asin} 评论导出为空，不能当作无差评')
        if entry.get('source_sha256') and entry['source_sha256'] != payload['source_sha256']:
            raise ValueError(f'{asin} 评论源指纹发生变化')
        checked.append({k: payload[k] for k in ('asin', 'source_file', 'source_sha256', 'review_count', 'translation', 'warnings')})
        for key in ('source', 'download_evidence_file', 'download_evidence_sha256', 'review_availability', 'supporting_files'):
            if key in payload:
                checked[-1][key] = payload[key]
    return checked


class Workflow:
    def __init__(self, directory):
        self.directory = Path(directory).resolve()
        self.timer = ModuleTimer(self.directory)
        self.state = read_json(self.directory / 'workflow.json')
        if self.state.get('schema') != 'research-workflow.v1':
            raise ValueError('不支持的工作流状态版本')

    def path(self, value):
        path = Path(value)
        return (path if path.is_absolute() else self.directory / path).resolve()

    def event(self, event, **fields):
        record = {'time': now(), 'run_id': self.state['run_id'], 'event': event, **fields}
        with (self.directory / 'events.jsonl').open('a', encoding='utf-8') as handle:
            handle.write(json.dumps(record, ensure_ascii=False) + '\n')

    def save(self):
        self.state['updated_at'] = now()
        self.state['timing_reports'] = self.timer.export()
        write_json(self.directory / 'workflow.json', self.state)

    def integrity(self):
        expected = {self.state['source']: self.state['source_sha256'], self.state['snapshot']: self.state['source_sha256']}
        expected.update(self.state.get('initial_files',{}))
        for stage in self.state['stages'].values():
            if stage['status'] == 'succeeded':
                expected.update(stage['files'])
        for filename, digest in expected.items():
            if not Path(filename).is_file() or sha(filename) != digest:
                raise ValueError(f'原件、检查点或评论证据已变化：{filename}；请建立新批或 reset 后重新验收')

    def next_stage(self):
        return next((s for s, item in self.state['stages'].items() if item['status'] != 'succeeded'), None)

    def task(self, stage, reason):
        attempts = self.state['stages'][stage].get('attempts', [])
        latest = attempts[-1] if attempts else {}
        commands = latest.get('commands', [])
        command = commands[-1] if commands else {}
        evidence = []
        attempt_dir = Path(latest['directory']) if latest.get('directory') else None
        evidence_error = None
        try:
            if attempt_dir is not None and attempt_dir.is_dir():
                evidence = [str(path.resolve()) for path in attempt_dir.rglob('failure-evidence.json')
                            if path.resolve().is_relative_to(self.directory)]
        except (OSError, ValueError) as error:
            evidence_error = type(error).__name__
        task = {'run_id': self.state['run_id'], 'stage': stage, 'status': self.state['stages'][stage]['status'],
                'reason': reason, 'workbook': self.state['current_workbook'], 'context': self.state['context'],
                'documentation': str(ROOT / DOCS[stage]), 'sources': self.state.get('sources', []),
                'recovery_documentation': str(ROOT / 'docs/ai_recovery.md'),
                'keyword_gaps': self.state.get('keyword_gaps', {}),
                'timing_reports': self.timer.paths,
                'diagnostics': {'attempt_directory': str(attempt_dir) if attempt_dir else None,
                                'stdout': command.get('stdout'), 'stderr': command.get('stderr'),
                                'error_type': command.get('error_type'), 'failure_evidence': evidence,
                                'keyword_export_task': str(self.directory / 'keyword-export-task.json')
                                    if (self.directory / 'keyword-export-task.json').is_file() else None,
                                'evidence_index_error': evidence_error},
                'completion': 'AI继续执行本阶段独立入口，再用 run --recipe 记录命令；已有成果可用 accept --result 导入并验收。',
                'result_fields': {'workbook': '本阶段检查点绝对路径',
                                  'analyses': '评价阶段必须提供本批全部分析JSON路径列表',
                                  'manifests': '下载阶段提供现有下载manifest.json路径列表',
                                  'keyword_status': '关键词阶段可提供绑定工作簿指纹的本批逐词状态文件'},
                'notes': '当前Codex先自行诊断日志、页面和文件，选择有效方法恢复并接续，不因脚本退出直接向用户求助。保留成功结果；下载先核对原导出和已落盘文件，未完成时不重复点击。确实无法解决或需要本人操作才反馈。'}
        if stage == 'market_research':
            task['stage_guidance'] = ('先检查影响上架时间等市场图表判断的数据缺项，按需补采可核实字段后再制图。'
                                      '正常空值保留未知，不填0，不为无关空值停工。补数会改变统计时及时重算，避免写完结论后返工。'
                                      '市场报告优先复用当前集合已生成的弹窗或横幅入口，核对新报告归属并保存三图。')
        write_json(self.directory / 'next-task.json', task)
        return task

    def validate(self, stage, result):
        path = self.path(result.get('workbook', self.state['current_workbook']))
        gates.validate_zip_package(path)
        context = workbook_context(path, self.state['context']['site'],
                                   image_preflight=self.state.get('source_image_preflight', False))
        if context != self.state['context']:
            raise ValueError('检查点的商品源或两组ASIN与本批不一致，禁止复用')
        files = {str(path): sha(path)}
        extra = {}
        if stage == 'source_images':
            from shared.source_images import validate_source_images
            validate_source_images(path)
        elif stage == 'keyword_research':
            extra['keyword_gaps'] = {}
            status_file = self.path(result['keyword_status']) if result.get('keyword_status') else None
            gates.validate_keyword_research(path, keyword_status=status_file)
            if status_file:
                files[str(status_file)] = sha(status_file)
                extra['keyword_gaps'] = {key: sorted(value) for key, value in read_gaps(path, status_file).items()}
                if extra['keyword_gaps']:
                    self.event('keyword_gaps_recorded', keywords=list(extra['keyword_gaps']), status_file=str(status_file))
        elif stage == 'category_layout':
            gates.validate_category_layout(path)
        elif stage == 'review_download':
            sources = download_sources(result, self.directory, context['competitor_asins'])
            files.update({r['source_file']: r['source_sha256'] for r in sources})
            files.update({r['download_evidence_file']: r['download_evidence_sha256']
                          for r in sources if r.get('download_evidence_file')})
            for record in sources:
                files.update(record.get('supporting_files', {}))
            extra['sources'] = sources
        elif stage == 'market_research':
            gates.validate_category_research(path)
            gates.validate_overview_charts(path)
        elif stage == 'competitor_basics':
            gates.validate_competitor_basics(path, require_evaluation_blank=False)
        elif stage == 'review_analysis':
            paths = [self.path(p) for p in result.get('analyses', [])]
            analyses = load_analyses(paths)
            gates.validate_competitor_review_analysis(path, analyses=analyses, require_sources=True)
            downloaded = {s['asin']: s['source_sha256'] for s in self.state.get('sources', [])}
            if {a['asin']: a['source_sha256'] for a in analyses} != downloaded:
                raise ValueError('评价分析来源与本批已验收下载不一致')
            files.update({str(p): sha(p) for p in paths})
            extra['analyses'] = [str(p) for p in paths]
        elif stage == 'market_narrative':
            gates.validate_market_narrative(path)
        elif stage == 'final':
            self.validate_final(path)
        return path, files, extra

    def validate_final(self, path):
        scope = self.state['scope']
        if 'source_images' in self.state['stages']:
            from shared.source_images import validate_source_images
            validate_source_images(path)
        analyses = load_analyses(self.state.get('analyses', []))
        if scope == 'full':
            gates.validate_final_package(path, template_path=Path(self.state['snapshot']), review_analyses=analyses,site=self.state['context']['site'])
        else:
            if scope in {'keywords', 'market'}:
                gates.validate_keyword_research(path)
            if scope == 'market':
                gates.validate_category_research(path)
                gates.validate_overview_charts(path)
                gates.validate_market_narrative(path)
            if scope in {'reviews', 'competitor'}:
                gates.validate_competitor_review_analysis(path, analyses=analyses, require_sources=True)

    def accept(self, stage, result, *, imported=True):
        if imported and stage == 'final':
            raise ValueError('final必须由统一入口执行强制验收和嵌入，不能导入完成标记')
        if stage != self.next_stage():
            raise ValueError('只能验收当前待办阶段，不能跳过前置阶段或覆盖成功结果')
        try:
            path, files, extra = self.validate(stage, result)
        except Exception as error:
            if imported:
                self.state['stages'][stage].update(status='failed', error=str(error))
                self.timer.finish('stage.' + stage, *STAGE_TIMINGS[stage], status='failed')
                self.state['status'] = 'failed'
                self.event('checkpoint_rejected', stage=stage, error=str(error))
                self.save()
                self.task(stage, str(error))
            raise
        item = self.state['stages'][stage]
        item.pop('error', None)
        if stage == 'final':
            for evidence in (Path(item['floating']), path.parent / 'embedding.json'):
                files[str(evidence)] = sha(evidence)
        item.update(status='succeeded', workbook=str(path), files=files, finished_at=now())
        self.timer.finish('stage.' + stage, *STAGE_TIMINGS[stage])
        self.state.update(extra, current_workbook=str(path), status='running')
        self.event('checkpoint_imported' if imported else 'stage_succeeded', stage=stage, workbook=str(path), files=files)
        self.save()

    def command(self, stage, attempt, index, spec):
        """参数数组直接启动，不经shell；分别落盘真实输出和退出码。"""
        argv = spec['argv']
        if not isinstance(argv, list) or not argv or not all(isinstance(v, str) and v for v in argv):
            raise ValueError('命令argv必须是非空字符串数组，禁止shell命令拼接')
        stdout, stderr = attempt / f'{index}.stdout.log', attempt / f'{index}.stderr.log'
        record = {'stage': stage, 'argv': argv, 'cwd': str(ROOT), 'started_at': now(),
                  'stdout': str(stdout), 'stderr': str(stderr)}
        self.event('command_started', **record)
        start = time.monotonic()
        timeout = float(spec.get('timeout', 3600))
        if timeout <= 0:
            raise ValueError('命令超时必须大于0')
        env = dict(os.environ, PYTHONUTF8='1', PYTHONIOENCODING='utf-8')
        env[TIMING_DIR_ENV] = str(self.directory)
        env[TIMING_PARENT_ENV] = 'stage.' + stage
        env['PYTHONPATH'] = str(ROOT / 'modules') + os.pathsep + str(ROOT)
        runtime = ROOT / '.workflow-state/runtime.json'
        if runtime.exists() and read_json(runtime).get('node_modules'):
            env['CODEX_NODE_MODULES'] = read_json(runtime)['node_modules']
        process = None
        try:
            with stdout.open('wb') as out, stderr.open('wb') as err:
                process = subprocess.Popen(argv, cwd=ROOT, env=env, stdout=out, stderr=err)
                while True:
                    try:
                        remaining = max(0.01, timeout - (time.monotonic() - start))
                        code = process.wait(timeout=min(30, remaining))
                        break
                    except subprocess.TimeoutExpired:
                        elapsed = time.monotonic() - start
                        self.event('command_progress', stage=stage, pid=process.pid, elapsed_seconds=round(elapsed, 2))
                        self.timer.export()
                        print(json.dumps({'stage': stage, 'status': 'running', 'elapsed_seconds': round(elapsed),
                                          'stdout': str(stdout), 'stderr': str(stderr)}, ensure_ascii=False), flush=True)
                        if elapsed >= timeout:
                            raise TimeoutError(f'{stage} 命令超过 {timeout:g} 秒，保留日志和页面后定点恢复')
        except BaseException as error:
            record.update(error=str(error), error_type=type(error).__name__)
            if process is not None and process.poll() is None:
                try:
                    record['cleanup'] = terminate_command_tree(process)
                except Exception as cleanup_error:
                    record['cleanup_error'] = f'{type(cleanup_error).__name__}: {cleanup_error}'
                try:
                    process.wait(timeout=5)
                except Exception as wait_error:
                    record['cleanup_wait_error'] = f'{type(wait_error).__name__}: {wait_error}'
            record['exit_code'] = process.returncode if process else None
            raise
        else:
            record['exit_code'] = code
            if code:
                message = f'{stage} 命令退出码{code}；检查 {stderr} 和 {stdout}'
                record.update(error=message, error_type='RuntimeError')
                raise RuntimeError(message)
        finally:
            record.update(finished_at=now(), elapsed_seconds=round(time.monotonic()-start, 3))
            self.event('command_finished', **record)
            self.state['stages'][stage]['attempts'][-1]['commands'].append(record)
            self.save()

    def defaults(self, stage, attempt):
        python = self.state['python']
        current = self.state['current_workbook']
        if stage == 'source_images':
            output = attempt / 'source-images.xlsx'
            return {'commands': [{'argv': [python, '-m', 'shared.source_images',
                    '--workbook', current, '--output', str(output), '--cache-dir', str(self.directory / 'source-image-cache'),
                    '--site', self.state['context']['site'], '--postal-code', self.state['postal_code']]}],
                    'workbook': str(output)}
        if stage == 'keyword_research':
            output = attempt / 'keywords.xlsx'
            return {'commands': [{'argv': [python, 'scripts/run_workflow.py', '--source', current,
                    '--python', python, '--output-dir', str(attempt / 'cache'), '--final-output', str(output),
                    '--steps', 'keyword_research', '--site', self.state['context']['site'],
                    '--keyword-backfill-export-checkpoint', str(self.directory / 'keyword-export-task.json'),
                    '--amazon-postal-code', self.state['postal_code'], '--keyword-ppc-bid-mode', 'latest-week',
                    '--keyword-trends-use-existing-browser']}], 'workbook': str(output),
                    'keyword_status': str(status_path(output))}
        if stage == 'review_download':
            if self.state['stages'][stage]['attempts']:
                return None
            if 'category_layout' in self.state['stages']:
                argv = [python, 'scripts/run_review_prefetch.py', '--workbook', current]
            else:
                argv = [python, 'modules/review_research/download_sellersprite_reviews.py',
                        *self.state['context']['competitor_asins']]
            return {'commands': [{'argv': [*argv, '--site', self.state['context']['site'], '--output-dir', str(attempt / 'download'),
                    '--postal-code', self.state['postal_code']]}], 'discover_downloads': True}
        return None

    def deliver(self):
        from shared.report_delivery import publish
        destination = Path(self.state.get('delivery_dir') or Path.home() / 'Desktop' / '亚马逊产品调研流程输出表')
        self.state['delivery_dir'] = str(destination)
        self.state.pop('delivery', None)
        try:
            with self.timer.measure('stage.final.delivery', 'delivery', '报告命名与单文件交付'):
                delivery = publish(self.state, self.directory, destination)
        except (ValueError, OSError, KeyError) as error:
            self.state.update(status='delivery_failed', delivery_error=str(error))
            self.event('delivery_failed', error=str(error))
            self.save()
            raise
        self.state.pop('delivery_error', None)
        self.state['delivery'] = delivery
        self.event('delivery_succeeded', **delivery)

    def check_display(self, review=None, retry=False):
        """嵌图验收之后执行，出现问题只重试快检，保留之前的检查点。"""
        from shared.display_check import prepare_check, confirm_review, review_task
        final = self.state['stages']['final']
        report = Path(final['workbook'])
        plan = self.state.get('display_check')
        task_file = self.directory / 'next-task.json'
        if plan and plan['status'] == 'succeeded' and plan['sha256'] == sha(report):
            return 0
        if plan and plan['status'] == 'failed' and not retry:
            return 1
        if review is not None and (not plan or retry):
            raise ValueError('请先生成本批预览再提交检查结果')
        if not plan or retry:
            if plan:
                self.state.setdefault('display_history', []).append(plan)
                self.timer.finish('display.review', status='interrupted', only_running=True)
            try:
                before = Path(final['floating'])
                manifest = read_json(report.parent / 'embedding.json')
                plan = prepare_check(report, before, self.state['scope'], manifest, self.directory, self.timer)
                self.state['display_check'] = plan
                self.event('display_previews_ready', check_id=plan['check_id'])
            except Exception as exc:
                self.state['display_check'] = {'status': 'failed', 'error': str(exc)}
                self.state['status'] = 'display_failed'
                self.event('display_failed', error=str(exc))
                write_json(task_file, {'stage': 'display_check', 'status': 'failed', 'error': str(exc),
                                       'documentation': str(ROOT/'docs/fast_display_check.md')})
                self.save()
                return 1
        if review is None:
            self.state['status'] = 'waiting_ai'
            write_json(task_file, review_task(plan))
            self.save()
            return 2
        passed = confirm_review(plan, review, self.timer)
        self.state['status'] = 'running' if passed else 'display_failed'
        self.event('display_reviewed', check_id=plan['check_id'], issues=plan['issues'])
        if passed:
            task_file.unlink(missing_ok=True)
        else:
            write_json(task_file, {**review_task(plan), 'issues': plan['issues']})
        self.save()
        return 0 if passed else 1

    def drive(self, recipe=None, retry=False, display_review=None):
        """持续执行可用脚本；需要AI时输出任务，未完成返回2，失败返回1。"""
        self.integrity()
        if display_review is not None and (self.next_stage() or not self.state.get('display_check')):
            raise ValueError('尚未生成本批显示检查预览')
        recipes = (recipe or {}).get('stages', {})
        if set(recipes) - set(self.state['stages']) or 'final' in recipes:
            raise ValueError('recipe包含本批范围外阶段或保留的final阶段；最终验收和嵌入不能替换')
        from shared.report_delivery import bound_screening
        if self.next_stage() is None and not self.state['stages']['final'].get('screened_sha256'):
            # 旧版双文件批次只重建最终阶段，保留此前采集、补齐和分析结果。
            if bound_screening(self.state, self.directory):
                self.reset('final', '将本批筛选页纳入同一调研工作簿')
        if self.next_stage() is None and self.state['status'] in {'completed', 'completed_scope'}:
            # 旧批次或交付文件缺失时仅补交副本，绝不重新采集或嵌图。
            delivery = self.state.get('delivery', {})
            hashes = delivery.get('hashes', {})
            if set(hashes) == {'workbook'} and all(Path(delivery[k]).is_file() and sha(delivery[k]) == v for k, v in hashes.items()):
                self.timer.export()
                return 0
        while stage := self.next_stage():
            item = self.state['stages'][stage]
            if item['status'] in {'failed', 'running'} and not retry:
                self.task(stage, '前次失败或被中断，先核对日志和已有导出，再明确 --retry 或 accept 导入成果')
                return 1
            attempt = self.directory / stage / f'attempt-{len(item["attempts"]) + 1:03d}'
            attempt.mkdir(parents=True, exist_ok=True)
            spec = recipes.get(stage) or self.defaults(stage, attempt)
            # 首次交给AI时就开始，重复查询和续跑不重置原开始时间。
            self.timer.begin('stage.' + stage, *STAGE_TIMINGS[stage],
                             status='waiting_ai' if spec is None and stage != 'final' else 'running')
            if spec is None and stage != 'final':
                item['status'] = 'waiting_ai'
                self.state['status'] = 'waiting_ai'
                self.event('stage_waiting_ai', stage=stage)
                self.save()
                self.task(stage, '需要当前AI读取规则，完成语义、页面操作或定点恢复；不是完整交付')
                return 2
            item.update(status='running', started_at=now())
            item.pop('error', None)
            item.pop('finished_at', None)
            item['attempts'].append({'started_at': now(), 'directory': str(attempt), 'commands': []})
            self.state['status'] = 'running'
            self.event('stage_started', stage=stage, attempt=str(attempt))
            self.save()
            try:
                if stage == 'final':
                    from shared.cell_image_embedding import embed_final_images
                    current = Path(self.state['current_workbook'])
                    from shared.report_site import normalize_competitor_title
                    title_result=normalize_competitor_title(current,attempt/'report-site.xlsx',self.state['context']['site'])
                    current = Path(title_result['workbook'])
                    screened = bound_screening(self.state, self.directory)
                    if screened:
                        from shared.screened_sheet import append_screened_sheet
                        with self.timer.measure('stage.final.screened_sheet', 'delivery', '合入AI自动筛选数据源'):
                            current = append_screened_sheet(current, screened['path'], attempt/'report-screened.xlsx')
                        item['screened_sha256'] = screened['sha256']
                    self.validate_final(current)
                    output = attempt / 'report-embedded.xlsx'
                    embedding = embed_final_images(current, output)
                    write_json(attempt / 'embedding.json', embedding)
                    item['floating'] = str(current)
                    spec = {'workbook': str(output)}
                    self.event('images_embedded', output=str(output), embedded=embedding['embedded'])
                else:
                    spec = json.loads(json.dumps(spec))
                    substitutions = {'{python}': self.state['python'], '{workbook}': self.state['current_workbook'],
                                     '{run_dir}': str(self.directory), '{attempt}': str(attempt),
                                     '{site}': self.state['context']['site'], '{postal_code}': self.state['postal_code']}
                    def expand(value):
                        if isinstance(value, str):
                            for key, replacement in substitutions.items():
                                value = value.replace(key, replacement)
                            return value
                        if isinstance(value, list):
                            return [expand(v) for v in value]
                        if isinstance(value, dict):
                            return {k: expand(v) for k, v in value.items()}
                        return value
                    spec = expand(spec)
                    if not spec.get('commands'):
                        raise ValueError('run阶段必须提供commands；复用已有成果请用accept，不能伪称本次执行')
                    for index, command in enumerate(spec['commands'], 1):
                        self.command(stage, attempt, index, command)
                    if spec.get('discover_downloads'):
                        manifests = sorted((attempt / 'download').rglob('manifest.json'))
                        spec['manifests'] = [str(p) for p in manifests]
                        if not manifests:
                            raise ValueError('下载命令未生成本次清单')
                        manifest = read_json(manifests[-1])
                        for key in ('market_checkpoint', 'product_images', 'basics', 'metrics'):
                            candidate = manifest.get(key)
                            if isinstance(candidate, dict) and candidate.get('output'):
                                spec['workbook'] = candidate['output']
                                break
                self.integrity()
                self.accept(stage, spec, imported=False)
                item['attempts'][-1]['finished_at'] = now()
                self.save()
            except (Exception, KeyboardInterrupt) as error:
                item.update(status='failed', error=str(error), finished_at=now())
                item['attempts'][-1].update(error=str(error), finished_at=item['finished_at'])
                self.state['status'] = 'failed'
                self.timer.fail_running('stage.' + stage)
                self.event('stage_failed', stage=stage, error=str(error))
                self.save()
                self.task(stage, str(error))
                return 1
            retry = False
        # 老批次已经交付的成果仅补交副本，可通过独立入口另做快检。
        if self.state['stages']['final'].get('floating') or not self.state.get('finished_at'):
            code = self.check_display(display_review, retry)
            if code:
                return code
        self.deliver()
        self.state['status'] = 'completed' if self.state['scope'] == 'full' else 'completed_scope'
        self.state.setdefault('finished_at', now())
        self.event('workflow_finished', scope=self.state['scope'], workbook=self.state['current_workbook'])
        self.save()
        (self.directory / 'next-task.json').unlink(missing_ok=True)
        return 0

    def reset(self, stage, reason):
        """保留全部旧产物和日志，只撤销指定阶段及后续成功标记。"""
        if stage not in self.state['stages'] or not reason.strip():
            raise ValueError('需要本批有效阶段和重置原因')
        stages = list(self.state['stages'])
        index = stages.index(stage)
        for name in stages[index:]:
            item = self.state['stages'][name]
            self.state.setdefault('history', []).append(json.loads(json.dumps({'stage': name, **item})))
            self.state['stages'][name] = {'status': 'pending', 'attempts': item['attempts']}
        previous = self.state['stages'][stages[index-1]] if index else None
        self.state['current_workbook'] = previous['workbook'] if previous and previous['status'] == 'succeeded' else self.state.get('initial_workbook', self.state['snapshot'])
        if 'keyword_research' in stages[index:]:
            self.state.pop('keyword_gaps', None)
        if 'review_download' in stages[index:]:
            self.state.pop('sources', None)
        if 'review_analysis' in stages[index:]:
            self.state.pop('analyses', None)
        self.state['status'] = 'pending'
        self.state.pop('finished_at', None)
        self.state.pop('delivery', None)
        self.state.pop('delivery_error', None)
        if 'keyword_research' in stages[index:]:
            self.state.pop('keyword_zh', None)
        if self.state.get('display_check'):
            self.state.setdefault('display_history', []).append(self.state.pop('display_check'))
            self.timer.finish('display.review', status='interrupted', only_running=True)
        self.timer.reset(['display'] + ['stage.' + name for name in stages[index:]], reason)
        self.event('stages_reset', stage=stage, reason=reason)
        self.save()
        (self.directory / 'next-task.json').unlink(missing_ok=True)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(dest='action', required=True)
    start = sub.add_parser('start', help='建立本批并持续执行至完成或需要AI任务')
    start.add_argument('--source', type=Path, help='沿用已填写的调研模板')
    start.add_argument('--asin', help='主商品 ASIN')
    start.add_argument('--products', type=Path, help='自带商品数据源，跳过 AI 找竞品')
    start.add_argument('--competitor-count', type=int, default=150)
    start.add_argument('--keyword-asins', help='指定反查名单，以 / 分隔')
    start.add_argument('--competitor-asins', help='指定分析名单，以 / 分隔')
    start.add_argument('--scope', choices=(*SCOPES, 'select', 'prepare'), default='full')
    start.add_argument('--site')
    start.add_argument('--postal-code')
    run = sub.add_parser('run', help='从检查点续跑，已成功阶段不再执行')
    run.add_argument('--retry', action='store_true')
    run.add_argument('--display-review', type=Path, help='交回本批所有预览的AI显示检查结果')
    for command in (start, run):
        command.add_argument('--ai-export', type=Path, help='复用已有 AI 找竞品导出')
        command.add_argument('--task-id', help='继续已提交的 AI 找竞品任务')
        command.add_argument('--product-export', type=Path, help='按 ASIN 匹配的商品明细导出')
        command.add_argument('--product-name', help='用于页签的产品简称')
        command.add_argument('--scores', type=Path, help='本批动态评分及排除原因')
        command.add_argument('--screening', type=Path, help='覆盖本批全部商品的相关性清洗决定')
    accept = sub.add_parser('accept', help='只读验收AI或独立入口已完成的成果，再继续后续阶段')
    accept.add_argument('--stage', choices=STAGES, required=True)
    accept.add_argument('--result', type=Path, required=True)
    sub.add_parser('status', help='核验指纹并显示本批真实状态')
    timings = sub.add_parser('timings', help='按调研表模块导出开始、结束和耗时，不执行业务')
    timings.add_argument('--run-dir', type=Path, required=True)
    reset = sub.add_parser('reset', help='撤销指定阶段及后续标记，不删除产物')
    reset.add_argument('--stage', choices=STAGES, required=True)
    reset.add_argument('--reason', required=True)
    for command in (start, run, accept, reset, sub.choices['status']):
        command.add_argument('--run-dir', type=Path, required=True)
    for command in (start, run, accept):
        command.add_argument('--delivery-dir', type=Path, help='调研报告输出目录，默认桌面亚马逊产品调研流程输出表')
        command.add_argument('--keyword-zh', help='最高相关产品数关键词缺译或误译时补充其中文译名')
        command.add_argument('--recipe', type=Path, help='本机阶段命令JSON，参数数组执行，不使用shell')
    args = parser.parse_args()
    try:
        with run_lock(args.run_dir):
            if args.action == 'timings':
                if not any((args.run_dir / name).exists() for name in ('workflow.json', 'selection.json', 'module-timing.json')):
                    raise ValueError('目录中没有本批调研或计时记录')
                timer = ModuleTimer(args.run_dir)
                print(json.dumps({'timing_reports': timer.export(), **timer.summary()}, ensure_ascii=False, indent=2))
                return 0
            preparing = (args.run_dir / 'selection.json').exists() and not (args.run_dir / 'workflow.json').exists()
            if args.action == 'start' and args.source:
                if (preparing or args.scope not in SCOPES or args.asin or args.products or args.ai_export
                        or args.keyword_asins or args.competitor_asins or args.scores or args.product_export or args.screening
                        or args.product_name or args.task_id):
                    raise ValueError('已填模板与新选款入口分开使用，请核对来源、范围与批次目录')
                workflow = new_run(args.source, args.run_dir, args.scope, args.site, args.postal_code)
            elif args.action == 'start' or preparing:
                if args.action not in ('start', 'run', 'status'):
                    raise ValueError('选款阶段使用 run 接续或 status 查询')
                from asin_workflow import prepare
                state = prepare(args)
                if state['status'] != 'ready' or args.action == 'status':
                    print(json.dumps(state, ensure_ascii=False, indent=2))
                    return 0 if state['status'] == 'completed_scope' else 2
                workflow = new_run(state['workbook'], args.run_dir, state['scope'], state['site'], state['postal'])
                for key in ('delivery_dir', 'keyword_zh'):
                    if state.get(key):
                        workflow.state[key] = state[key]
            else:
                workflow = Workflow(args.run_dir)
            if args.action == 'reset':
                workflow.reset(args.stage, args.reason)
                code = 2
            elif args.action == 'status':
                workflow.integrity()
                code = 0 if workflow.state['status'].startswith('completed') else 2
            else:
                workflow.integrity()
                if args.delivery_dir or args.keyword_zh:
                    workflow.state.pop('delivery', None)
                    if args.delivery_dir:
                        workflow.state['delivery_dir'] = str(args.delivery_dir.resolve())
                    if args.keyword_zh:
                        workflow.state['keyword_zh'] = args.keyword_zh
                    workflow.save()
                if args.action == 'accept':
                    workflow.accept(args.stage, read_json(args.result))
                recipe = read_json(args.recipe) if args.recipe else None
                review_path = getattr(args, 'display_review', None)
                code = workflow.drive(recipe, getattr(args, 'retry', False), read_json(review_path) if review_path else None)
            delivery = workflow.state.get('delivery', {})
            print(json.dumps({'status': workflow.state['status'], 'scope': workflow.state['scope'],
                              'next_stage': workflow.next_stage() or ('display_check' if workflow.state.get('display_check', {}).get('status') in ('waiting_ai', 'failed') else None),
                              'display_check': workflow.state.get('display_check'),
                              'workbook': delivery.get('workbook', workflow.state['current_workbook']),
                              'screened_sheet': delivery.get('screened_sheet'),
                              'checkpoint': workflow.state['current_workbook'], 'delivery': delivery,
                              **workflow.timer.result(),
                              'run_dir': str(workflow.directory)}, ensure_ascii=False, indent=2))
            return code
    except (ValueError, OSError, KeyError, gates.QualityGateError) as error:
        print(str(error), file=sys.stderr)
        return 1
