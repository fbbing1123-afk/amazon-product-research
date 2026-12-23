"""按需运行商品准备及选款，交给现有调度入口继续。"""
from pathlib import Path
import re

from run_ai_competitor import normalize_asin, run as find_competitors, validate_settings
from select_keyword_asins import (DIMENSIONS, REVIEW_GUIDANCE, read_candidates, rank_candidates,
                                  review_pages, select_asins)
from research_inputs import read_table, combine, write_candidates, write_report
from shared.asin_collection_links import build_collection_url, normalize_asins
from shared.brand_selection import sort_asins_by_monthly_sales
from shared.marketplaces import get_marketplace
from shared.product_identity import site_from_product_url
from shared.source_images import download_image, picture_bytes
from shared.research_workflow import read_json, write_json, sha, workbook_context


def parse_list(text):
    return normalize_asins(re.split(r'[/,，、\s]+', text)) if text else []


def prepare(args):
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
    if args.product_name:
        state['name'] = args.product_name
    if args.task_id:
        state['task_id'] = args.task_id
    if args.ai_export:
        if state['manual']:
            raise ValueError('自带商品表模式不能替换为 AI 导出')
        state['source'] = str(args.ai_export.resolve())
    for key in ('product_export', 'scores'):
        path = getattr(args, key)
        if path:
            state[key] = str(path.resolve())

    def wait(stage, message, **extra):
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
    if auto and not main:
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
    if (main and main not in raw and main not in details) or (
            needs_market and not state['manual'] and not details):
        if main and main not in raw and main not in details:
            state.pop('product_hash', None)
        targets = market if needs_market else [main]
        return wait('product_export', '按本批清单查询卖家精灵商品明细，核对主商品和站点，导出后用 run --product-export 接续。',
                    asins=targets, collection=build_collection_url(targets, site))
    products = combine(main, raw, details, site)
    state['missing_details'] = [a for a in market if details and a not in details and not state['manual']]
    selected = {}
    if auto:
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
                                    weight_reason=review.get('weight_reason'))
        else:
            selected = dict(keyword_asins=[main], competitor_asins=[main], shortfall=9, decisions=[])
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
               missing_details=state['missing_details']))
    if scope != 'select':
        if not state.get('name'):
            return wait('product_name', '根据主商品或用户指定名称确定产品简称，用 run --product-name 交回。')
        output = directory / 'prepared.xlsx'
        write_report(products, images, site, state['name'], keywords, competitors, output, main=state['main'])
        context = workbook_context(output, site, image_preflight=True)
        if context['keyword_asins'] != keywords or context['competitor_asins'] != competitors:
            raise ValueError('两组名单与模板回读结果不一致')
        state['workbook'] = str(output)
    state.update(status='completed_scope' if scope in ('select', 'prepare') else 'ready', next_stage=None)
    write_json(checkpoint, state)
    task.unlink(missing_ok=True)
    return state
