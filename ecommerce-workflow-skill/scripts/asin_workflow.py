"""按需运行商品准备及选款，交给现有调度入口继续。"""
from pathlib import Path
import re

from run_ai_competitor import normalize_asin, run as find_competitors, validate_settings
from select_keyword_asins import (DIMENSIONS, REVIEW_GUIDANCE, read_candidates, rank_candidates,
                                  review_pages, select_asins)
from research_inputs import read_table, combine, write_candidates, write_report
from product_screening import SCREENING_GUIDANCE, validate_screening, write_screened_copy
from shared.asin_collection_links import build_collection_url, normalize_asins
from shared.brand_selection import sort_asins_by_monthly_sales, select_top_brand_asins, competitor_ineligibility
from shared.marketplaces import get_marketplace
from shared.product_identity import site_from_product_url
from shared.source_images import download_image, picture_bytes
from shared.research_workflow import read_json, write_json, sha, workbook_context
from shared.module_timing import ModuleTimer


def parse_list(text):
    return normalize_asins(re.split(r'[/,，、\s]+', text)) if text else []


def _prepare(args, timer):
    """返回调研输入及批次信息。需要 AI 判断时留下待办，续跑不重复生成付费报告。"""
    directory = args.run_dir.resolve()
    checkpoint = directory / 'selection.json'
    task = directory / 'next-task.json'
    if args.action == 'start':
        if checkpoint.exists() or (directory / 'workflow.json').exists():
            raise ValueError('批次已存在，请用 run 续跑')
        if any((directory / name).exists() for name in ('candidates.xlsx', 'prepared.xlsx', 'lists.json', 'ai-export.xlsx')):
            raise ValueError('批次输出位置已被占用，请使用新目录')
        if args.products and (args.ai_export or args.task_id):
            raise ValueError('自带商品表和 AI 找竞品为不同来源，二选一')
        main = normalize_asin(args.asin) if args.asin else None
        state = dict(main=main, scope=args.scope, site=args.site, postal=args.postal_code,
                     manual=bool(args.products), count=args.competitor_count,
                     keywords=parse_list(args.keyword_asins), competitors=parse_list(args.competitor_asins))
        direct = ((args.scope == 'keywords' and state['keywords']) or
                  (args.scope == 'competitor' and state['competitors']))
        if direct and not (args.products or args.ai_export or args.task_id):
            state['direct'] = direct
        if not main and not args.products and not state.get('direct'):
            raise ValueError('请提供主 ASIN 或自带商品表')
        if args.products:
            state['source'] = str(args.products.resolve())
    else:
        state = read_json(checkpoint)
        if args.action == 'status' or state.get('status') == 'completed_scope':
            return state
    main, scope = state['main'], state['scope']
    if scope == 'reviews':
        raise ValueError('单独补评论请用 --source 提供已有竞品分析的调研表')
    if args.task_id and (state['manual'] or args.ai_export):
        raise ValueError('任务 ID 只用于续跑未导出的 AI 报告')
    if getattr(args, 'delivery_dir', None):
        state['delivery_dir'] = str(args.delivery_dir.resolve())
    if getattr(args, 'keyword_zh', None):
        state['keyword_zh'] = args.keyword_zh
    if args.product_name:
        state['name'] = args.product_name
    if args.task_id:
        state['task_id'] = args.task_id
    if args.ai_export:
        if state['manual']:
            raise ValueError('自带商品表模式不能替换为 AI 导出')
        state['source'] = str(args.ai_export.resolve())
    if args.product_export:
        if state.get('next_stage') == 'product_export':
            state.pop('product_hash', None)
            state['market_export_received'] = state.pop('product_export_scope', None) == 'market'
        else:
            state['market_export_received'] = True
    for key in ('product_export', 'scores', 'screening'):
        path = getattr(args, key)
        if path:
            state[key] = str(path.resolve())

    def wait(stage, message, **extra):
        key, label = {
            'ai_competitor': ('ai_competitor', 'AI找竞品报告与下载'),
            'recover_report': ('ai_competitor', 'AI找竞品报告与下载'),
            'product_export': ('main_details', '主商品资料补齐') if state.get('product_export_scope') == 'main'
                              else ('product_details', '清洗后商品资料补齐'),
            'screening': ('screening', '标题粗筛、五点及本地图片细筛'),
            'selection': ('selection', '相关度评分与竞品ASIN选取'),
            'product_name': ('workbook', '产品命名与调研表准备'),
        }[stage]
        timer.begin('prepare.' + key, 'preparation', label, status='waiting_ai')
        state.update(status='waiting_ai', next_stage=stage)
        write_json(checkpoint, state)
        write_json(task, dict(stage=stage, main=main, site=state['site'], message=message,
                              rules='docs/ai_competitor.md', **extra))
        return state

    def submitted(task_id):
        state['task_id'] = task_id
        write_json(checkpoint, state)

    if 'source' not in state and 'direct' not in state:
        site = get_marketplace(state['site']).code
        validate_settings(site, state['count'])
        state['site'] = site
        dest = directory / 'ai-export.xlsx'
        if state.get('attempted') and not state.get('task_id'):
            return wait('recover_report', '核实已有报告，使用 --task-id 或 --ai-export 接续，避免重复提交。')
        state['attempted'] = True
        wait('ai_competitor', '核对卖家精灵报告任务及下载文件，优先复用已生成报告。')
        try:
            result = find_competitors(asin=main, site=site, competitor_count=state['count'],
                                      destination=dest, timeout=1200, existing_task_id=state.get('task_id'),
                                      on_task=submitted)
        except Exception as error:
            raise ValueError(f'找竞品未完成，请检查任务记录及下载文件后续跑：{error}') from error
        state.update(source=str(dest), task_id=result['task_id'])
        write_json(checkpoint, state)
    if state.get('source'):
        timer.finish('prepare.ai_competitor', only_running=True)
    timer.begin('prepare.source_read', 'preparation', '商品数据源读取与核对')
    if state.get('direct'):
        # 指定名单单跑不创建找竞品报告，商品字段留给原模块按实际详情取数。
        raw = {asin: {'ASIN': asin} for asin in state['direct']}
        images, skipped = {}, []
        main = None
    else:
        path = Path(state['source'])
        digest = sha(path)
        if digest != state.setdefault('source_hash', digest):
            raise ValueError('候选表已发生变化，请使用新批次')
        raw, images, skipped = read_table(path, ai=not state['manual'])
    if not state['site']:
        links = (r.get('商品详情页链接') for r in raw.values())
        state['site'] = next((site_from_product_url(url) for url in links if url), 'US')
    site = state['site'] = get_marketplace(state['site']).code
    market = list(dict.fromkeys(([main] if main else []) + list(raw)))
    state.update(market_asins=market, skipped=skipped)
    needs_market = scope in ('market', 'full', 'prepare')
    needs_kw = needs_market or scope in ('keywords', 'select')
    needs_comp = scope in ('competitor', 'full', 'prepare', 'select')
    auto = (needs_kw and not state['keywords']) or (needs_comp and not state['competitors'])
    if (auto or state.get('screening')) and not main:
        raise ValueError('自动评分需提供 --asin，或直接指定所需的 ASIN 名单')
    details = {}
    if state.get('product_export'):
        detail_path = Path(state['product_export'])
        fingerprint = sha(detail_path)
        if fingerprint != state.setdefault('product_hash', fingerprint):
            raise ValueError('商品明细发生变化，请核对本批文件后重新选款')
        details, extra_images, _ = read_table(detail_path)
        images.update({k: v for k, v in extra_images.items() if k in market and k not in images})
        if not set(details).intersection(market):
            raise ValueError('商品明细与本批商品没有重合')
    timer.finish('prepare.source_read', only_running=True)
    if main in raw or main in details:
        timer.finish('prepare.main_details', only_running=True)
    if state.get('market_export_received'):
        timer.finish('prepare.product_details', only_running=True)
    if main and main not in raw and main not in details:
        state.pop('product_hash', None)
        state['product_export_scope'] = 'main'
        return wait('product_export', '先获取主商品明细供本批相关性判断，随后只补齐清洗保留名单。',
                    asins=[main], collection=build_collection_url([main], site))
    screening = None
    if (auto or state.get('screening')) and not state.get('direct'):
        timer.begin('prepare.screening', 'preparation', '标题粗筛、五点及本地图片细筛')
        if not state.get('screening'):
            evidence = directory / 'screening-candidates.xlsx'
            write_candidates(raw, combine(main, raw, details, site), images, evidence, main=main)
            rows = read_candidates(evidence)
            primary = next(r for r in rows if r['asin'] == main)
            candidates = [dict(r, rank=i) for i, r in enumerate(
                (r for r in rows if r['asin'] != main), 1)]
            preview = review_pages(evidence, directory / 'screening-review', primary, candidates)
            return wait('screening', SCREENING_GUIDANCE, source=state['source'],
                        source_sha256=state['source_hash'], asins=list(raw),
                        candidates=str(evidence), **preview)
        screening_path = Path(state['screening'])
        screening_hash = sha(screening_path)
        if state.get('screening_hash') and screening_hash != state['screening_hash']:
            raise ValueError('已验收的清洗决定发生变化，请使用新批次')
        screening = validate_screening(read_json(screening_path), raw, main=main, site=site,
                                      source_hash=state['source_hash'])
        cleaned = directory / 'AI自动筛选数据源.xlsx'
        if state.get('cleaned_source_hash'):
            if not cleaned.exists() or sha(cleaned) != state['cleaned_source_hash']:
                raise ValueError('清洗工作副本发生变化，请核对本批文件')
        else:
            write_screened_copy(Path(state['source']), cleaned, screening)
        state.update(screening_hash=screening_hash, cleaned_source=str(cleaned),
                     cleaned_source_hash=sha(cleaned))
        write_json(directory / 'screening-result.json', screening)
        write_json(checkpoint, state)
        retained = set(screening['retained_asins'])
        raw = {a: record for a, record in raw.items() if a in retained}
        market = list(dict.fromkeys(([main] if main else []) + list(raw)))
        state['market_asins'] = market
        images = {a: data for a, data in images.items() if a in market}
        timer.finish('prepare.screening', only_running=True)
    if needs_market and not state['manual'] and not state.get('market_export_received'):
        targets = market
        state['product_export_scope'] = 'market'
        return wait('product_export', '仅按清洗保留名单批量补齐商品明细，导出后用 run --product-export 接续。',
                    asins=targets, collection=build_collection_url(targets, site))
    products = combine(main, raw, details, site)
    state['missing_details'] = [a for a in market if details and a not in details and not state['manual']]
    selected = {}
    if auto:
        timer.begin('prepare.selection', 'preparation', '相关度评分与竞品ASIN选取')
        # 原始竞品表常缺主款。优先用明细中的主图链接，缺图时由 AI 补查详情页。
        cache = directory / f'{main}-main.img'
        if main not in images and products[main].get('商品主图'):
            try:
                if not cache.exists():
                    cache.write_bytes(download_image(products[main]['商品主图']))
                images[main] = picture_bytes(cache.read_bytes())[0]
            except (OSError, ValueError):
                cache.unlink(missing_ok=True)
        pool = directory / 'candidates.xlsx'
        write_candidates(raw, products, images, pool, main=main)
        rows = read_candidates(pool)
        primary, candidates = rank_candidates(rows, main)
        review = read_json(state['scores']) if state.get('scores') else {}
        if review and review.get('main') != main:
            raise ValueError('评分文件的主 ASIN 与本批不一致')
        exclusions = review.get('excluded', {})
        matches = review.get('matches', {})
        if not isinstance(matches, dict) or not isinstance(exclusions, dict):
            raise ValueError('matches 和 excluded 应以 ASIN 为键')
        eligible = {r['asin'] for r in candidates}
        if (matches.keys() | exclusions.keys()) - eligible or matches.keys() & exclusions.keys():
            raise ValueError('存在名单外、非有效销量或被同时评分和排除的商品')
        missing = [r['asin'] for r in candidates if r['asin'] not in matches and not exclusions.get(r['asin'])]
        if candidates and (not review or missing):
            preview = review_pages(pool, directory / 'review', primary, candidates)
            return wait('selection', REVIEW_GUIDANCE + '需比较全部有效销量候选，无法评分的在 excluded 中记录原因。'
                        '按主商品确定产品简称，用 run --product-name 和 --scores 交回。',
                        dimensions=DIMENSIONS, pending=missing, candidates=str(pool), **preview)
        if candidates:
            selected = select_asins(rows, main, matches, weights=review['weights'],
                                    weight_reason=review.get('weight_reason'),
                                    retained_asins=market, unscored_asins=exclusions)
        else:
            eligible = {r['asin'] for r in rows if competitor_ineligibility(r) is None}
            selected = dict(keyword_asins=[main], competitor_asins=[main], shortfall=9, decisions=[],
                            brand_selection=select_top_brand_asins(rows, eligible_asins=eligible),
                            competitor_ineligible={r['asin']: competitor_ineligibility(r)
                                                   for r in rows if r['asin'] != main})
        selected['excluded'] = exclusions
    keywords = (state['keywords'] or selected.get('keyword_asins', [])) if needs_kw else []
    competitors = (state['competitors'] or selected.get('competitor_asins', [])) if needs_comp else []
    # 竞品分析页按月销量从高到低排列，主 ASIN 不再固定占第一列。
    if competitors:
        competitors = sort_asins_by_monthly_sales(competitors, products)
        if selected:
            selected['competitor_asins'] = competitors
    state.update(keyword_asins=keywords, competitor_asins=competitors)
    write_json(directory / 'lists.json', dict(market_asins=market, keyword_asins=keywords,
               competitor_asins=competitors, scoring=selected, skipped=skipped,
               missing_details=state['missing_details'], screening=screening))
    timer.finish('prepare.selection', only_running=True)
    if scope != 'select':
        timer.begin('prepare.workbook', 'preparation', '产品命名与调研表准备')
        if not state.get('name'):
            return wait('product_name', '根据主商品或用户指定名称确定产品简称，用 run --product-name 交回。')
        output = directory / 'prepared.xlsx'
        write_report(products, images, site, state['name'], keywords, competitors, output, main=state['main'])
        context = workbook_context(output, site, image_preflight=True)
        if context['keyword_asins'] != keywords or context['competitor_asins'] != competitors:
            raise ValueError('两组名单与模板回读结果不一致')
        state['workbook'] = str(output)
        timer.finish('prepare.workbook', only_running=True)
    state.update(status='completed_scope' if scope in ('select', 'prepare') else 'ready', next_stage=None)
    write_json(checkpoint, state)
    task.unlink(missing_ok=True)
    return state


def prepare(args):
    """准备阶段及AI交接沿用同一计时，业务失败也保存已耗时间。"""
    timer = ModuleTimer(args.run_dir)
    try:
        state = _prepare(args, timer)
    except BaseException:
        timer.fail_running('prepare.')
        raise
    state.update(timer.result())
    return state
