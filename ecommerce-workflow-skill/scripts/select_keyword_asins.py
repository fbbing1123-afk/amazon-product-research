"""从卖家精灵 AI 竞品表选取拓展流量词 ASIN，按需写入调研模板副本。"""
from __future__ import annotations

import argparse
from copy import copy
from decimal import Decimal
from io import BytesIO
import json
from pathlib import Path
import re
import tempfile
from xml.dom import minidom
from zipfile import ZipFile

from openpyxl import load_workbook
from PIL import Image, ImageDraw, ImageOps

from append_main_product import set_cell, worksheet
from shared.brand_selection import (select_top_brand_asins, deduplicate_competitor_brands,
                                    competitor_ineligibility)
from shared.source_images import scan_source_images
from keyword_backfill.seller_sprite_keyword_tool import inspect_template, unique_asins


# 首轮按月销量选取，未满时再按实际得分从高到低补选。
FIRST_ROUND_SCORE = 8
DIMENSIONS = {
    "产品外观": ("整体造型", "结构", "布局", "安装方式"),
    "产品功能": ("核心功能", "实际兼容性"),
    "产品材质": ("主体材质", "主要受力部件及耐用性"),
    "产品用途": ("实际使用需求及可替代性",),
    "产品价格": ("规格可比价格",),
}
ITEMS = tuple(key for group in DIMENSIONS.values() for key in group)
REVIEW_GUIDANCE = (
    "数据源筛选和选款默认批量读取本批导出、已有详情证据及本地图片，不逐条打开浏览器访问整批商品。"
    "先按标题粗筛，再结合已有五点、关键特征和图片按主商品实际用途细筛。"
    "根据具体产品判断用途可迁移性、尺寸可比性，信息不足的商品不确定保留，缺五点不触发逐款网页补采。"
    "先核实主商品品类、消费者购买目的和必要兼容条件。依据购买动机一次性分配各子项权重，"
    "weights 合计10分，不适用项可为0，weight_reason 说明理由。同批共用权重。"
    "matches 逐款填写各项0到100的匹配度。8分表示加权匹配度80%，不能推算购买概率。"
    f"按月销量降序逐款看图，满分10分，首轮选{FIRST_ROUND_SCORE}分及以上的款。"
    "首轮未满须看完剩余候选，再按实际得分降序补选，同分优先月销量高的款。"
    "先判断消费者是否会为同一需求比较两款产品，再看外观、功能、材质、用途和价格。"
    "按实际可替代性看用途，不能仅因卖家宣传场景不同排除。"
    "最后结合同币种、尺寸、规格、件数及配件判断价差，不能只看标价。"
    "关键证据不足时标记不确定并保留在商品数据源，材质未知不等于不同，不虚构匹配度。"
    "无法可靠评分的候选记录缺证据原因，保留可比款的低分记录，明确不兼容的款不参与评分。"
    "仅主商品本身无法识别、后续最终入选竞品的必要取数或用户指定补查时定点访问详情页。"
)


def read_candidates(path: Path) -> list[dict]:
    """按列名提取原始证据，保留行号，方便核对筛选结果。"""
    book = load_workbook(path, read_only=True, data_only=True)
    try:
        if "Competitor Analysis" not in book.sheetnames:
            raise ValueError("需要 AI 找竞品导出的 Competitor Analysis 工作表")
        rows = book["Competitor Analysis"].iter_rows(values_only=True)
        headers = [str(h or "").strip() for h in next(rows, ())]
        for field in ("ASIN", "月销量", "价格"):
            if headers.count(field) != 1:
                raise ValueError(f"需要唯一的 {field} 列")
        spec_fields = [k for k in ("材质", "产品材质", "尺寸", "产品尺寸", "规格", "件数", "配件") if k in headers]
        result = []
        for number, values in enumerate(rows, 2):
            row = dict(zip(headers, values))
            asin = str(row.get("ASIN") or "").strip().upper()
            if not asin:
                continue
            if not re.fullmatch(r"[A-Z0-9]{10}", asin):
                raise ValueError(f"第 {number} 行 ASIN 无效")
            result.append({
                "row": number, "asin": asin, "price": row.get("价格"),
                "sales": monthly_sales(row.get("月销量")), "name": row.get("核心产品名"),
                "brand": row.get("品牌"),
                "rating": row.get("评分"), "review_count": row.get("评分数"),
                "features": row.get("关键特征概括"), "tags": row.get("标签"),
            })
            if spec_fields:
                result[-1]["specs"] = {k: row[k] for k in spec_fields}
        if not result:
            raise ValueError("竞品表没有有效 ASIN")
        return result
    finally:
        book.close()


def monthly_sales(value) -> int | None:
    text = str(value).strip().replace("，", ",")
    if not re.fullmatch(r"(?:\d+|\d{1,3}(?:,\d{3})+)(?:\.0+)?", text):
        return None
    return int(text.split(".")[0].replace(",", ""))


def rank_candidates(rows, main):
    """主商品单列，销量相同时保持原表顺序。上游已去重父体。"""
    main = main.strip().upper()
    primary = [r for r in rows if r["asin"] == main]
    if len(primary) != 1:
        raise ValueError("需要唯一的主商品行，请核对 ASIN 或先补入主商品")
    seen = {main}
    candidates = []
    for row in sorted(rows, key=lambda r: -(r["sales"] or 0)):
        if not row["sales"] or row["asin"] in seen:
            continue
        seen.add(row["asin"])
        candidates.append(dict(row, rank=len(candidates) + 1))
    return primary[0], candidates


def review_pages(path, folder, primary, candidates):
    """按原工作表行号关联图片，每页重复主商品，供当前 Codex 逐款目视判断。"""
    scan, _ = scan_source_images(path)
    if scan["sheet"] != "Competitor Analysis":
        raise ValueError("商品图片与 AI 竞品表不在同一页")
    media = {p["row"]: p["media"] for p in scan["products"] if p["status"] == "present"}
    folder.mkdir(parents=True, exist_ok=True)
    pages = []
    with ZipFile(path) as archive:
        for start in range(0, len(candidates), 11):
            items = [primary, *candidates[start:start + 11]]
            canvas = Image.new("RGB", (1200, 310 * ((len(items) + 3) // 4)), "white")
            draw = ImageDraw.Draw(canvas)
            for index, row in enumerate(items):
                x, y = (index % 4) * 300, (index // 4) * 310
                border = "#cb3232" if not index else "#d3d9df"
                draw.rectangle((x, y, x + 299, y + 309), outline=border, width=3)
                label = "MAIN" if not index else f'#{row["rank"]}'
                draw.text((x + 12, y + 9), f'{label}  {row["asin"]}', fill="#152635", font_size=19)
                part = media.get(row["row"])
                if part:
                    with Image.open(BytesIO(archive.read(part))) as image:
                        photo = ImageOps.contain(image.convert("RGBA"), (278, 232))
                        canvas.paste(photo, (x + 150 - photo.width // 2, y + 151 - photo.height // 2), photo)
                else:
                    draw.text((x + 70, y + 140), "Missing image", fill="red", font_size=18)
                price = str(row["price"] or "--").replace("€", "EUR ").replace("£", "GBP ").replace("¥", "JPY ")
                draw.text((x + 12, y + 277), f'{row["sales"] or "-"} / mo     {price}',
                          fill="#234659", font_size=17)
            stem = folder / f"compare-{start // 11 + 1:02}"
            canvas.save(stem.with_suffix(".png"))
            stem.with_suffix(".json").write_text(json.dumps(items, ensure_ascii=False, indent=2,
                                                             default=str), encoding="utf-8")
            pages.append(str(stem.with_suffix(".png")))
    return {"pages": pages, "missing_images": [r["asin"] for r in [primary, *candidates]
                                                if r["row"] not in media]}


def checked_items(label, values, cap):
    """权重及各款匹配度使用相同的子项，按十进制计算保留临界分数。"""
    if not isinstance(values, dict) or values.keys() != set(ITEMS):
        raise ValueError(f"{label} 需要完整分项 {list(ITEMS)}")
    for key, value in values.items():
        if type(value) not in (int, float) or not 0 <= value <= cap:
            raise ValueError(f"{label} 的{key}须为 0 到 {cap} 之间的数字")
    return {key: Decimal(str(value)) for key, value in values.items()}


def select_asins(rows, main, matches, count=9, *, weights, retained_asins,
                 weight_reason=None, unscored_asins=()):
    """优先按销量选够首轮竞品，名额有余再按相似度补选。主商品免评分。"""
    if not 1 <= count <= 9:
        raise ValueError("主商品占一个名额，另选 1 至 9 款竞品")
    main = main.strip().upper()
    retained = set(retained_asins)
    unknown_retained = retained - {row['asin'] for row in rows}
    if unknown_retained:
        raise ValueError(f'清洗保留名单含表外 ASIN：{sorted(unknown_retained)}')
    rows = [row for row in rows if row['asin'] in retained or row['asin'] == main]
    primary, candidates = rank_candidates(rows, main)
    caps = checked_items("本批权重", weights, 10)
    if sum(caps.values()) != 10:
        raise ValueError("本批权重合计须为 10 分")
    if not isinstance(matches, dict):
        raise ValueError("matches 须为以 ASIN 为键的分项匹配度表")
    unknown = set(matches) - {r["asin"] for r in rows}
    if unknown:
        raise ValueError(f"评分含本批表外 ASIN：{sorted(unknown)}")
    unscored = set(unscored_asins)
    if unscored.intersection(matches):
        raise ValueError('同一商品不能同时评分和标记无法评分')
    dimension_weights = {name: float(sum(caps[k] for k in keys)) for name, keys in DIMENSIONS.items()}
    totals, points = {}, {}
    for asin, raw in matches.items():
        rates = checked_items(asin, raw, 100)
        weighted = {k: caps[k] * rates[k] / 100 for k in ITEMS}
        totals[asin] = sum(weighted.values())
        points[asin] = {k: float(value) for k, value in weighted.items()}
    first_round, reserves = [], []
    for row in candidates:
        asin = row["asin"]
        if asin not in totals:
            continue
        if totals[asin] >= FIRST_ROUND_SCORE:
            first_round.append(asin)
        else:
            reserves.append(asin)
    first_round = first_round[:count]
    # 稳定排序让同分款沿用月销量降序，销量也相同时沿用原表顺序。
    fallback = sorted(reserves, key=totals.get, reverse=True)[:count - len(first_round)]
    selected = [primary["asin"], *first_round, *fallback]
    # 竞品分析从全部已评分候选中选，不受反查名额及首轮门槛影响。
    ranked = sorted((r["asin"] for r in candidates if r["asin"] in totals
                     and competitor_ineligibility(r) is None),
                    key=totals.get, reverse=True)
    decisions = []
    for row in candidates:
        asin = row["asin"]
        total = totals.get(asin)
        if asin in first_round:
            reason = "首轮入选"
        elif asin in fallback:
            reason = "按相似度补选"
        elif total is None:
            reason = "未评分"
        else:
            reason = "已选满"
        decisions.append({k: row[k] for k in ("rank", "asin", "row", "price", "sales")} | {
            "score": float(total) if total is not None else None,
            "match_percent": float(total * 10) if total is not None else None,
            "points": points.get(asin), "reason": reason,
        })
    eligible = {r['asin'] for r in rows if competitor_ineligibility(r) is None
                and r['asin'] not in unscored}
    brand_selection = select_top_brand_asins(rows, eligible_asins=eligible)
    competitor_candidates = list(dict.fromkeys([
        primary["asin"],
        *ranked[:6],
        *brand_selection["asins"],
    ]))
    products = {row["asin"]: row for row in rows}
    competitor_asins = deduplicate_competitor_brands(
        competitor_candidates, products, main_asin=primary["asin"], main_occupies_brand=main in eligible)
    return {"main": primary["asin"], "keyword_asins": selected, "shortfall": count + 1 - len(selected),
            "competitor_asins": competitor_asins,
            "brand_duplicates_removed": [asin for asin in competitor_candidates if asin not in competitor_asins],
            "brand_selection": brand_selection,
            "competitor_ineligible": {r['asin']: competitor_ineligibility(r) or '资料不足，未参与相似度评分'
                                     for r in rows if r['asin'] != main and r['asin'] not in eligible},
            "weights": weights, "dimension_weights": dimension_weights, "weight_reason": weight_reason,
            "first_round_score": FIRST_ROUND_SCORE, "fallback_asins": fallback, "decisions": decisions}


def write_template(template: Path, output: Path, asins: list[str]) -> None:
    """只替换市场调研 A3，在提交副本前用实际反查入口核对名单。"""
    if output.exists() or output.suffix.lower() != ".xlsx":
        raise ValueError("输出必须是新的 .xlsx 文件")
    if not 1 <= len(asins) <= 10 or unique_asins(asins) != asins:
        raise ValueError("反查名单须包含 1 至 10 个不同的有效 ASIN")
    book = load_workbook(template, read_only=True, rich_text=True)
    try:
        sheets = [ws for ws in book if ws.title.strip().endswith("市场调研")]
        if len(sheets) != 1:
            raise ValueError("需要唯一的市场调研工作表")
        title = sheets[0].title
        old = sheets[0]["A3"].value
        if old and "竞品关键词反查" not in str(old):
            raise ValueError("市场调研 A3 内容与当前模板不符")
    finally:
        book.close()

    output.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(dir=output.parent) as folder:
        staged = Path(folder) / "keywords.xlsx"
        with ZipFile(template) as source, ZipFile(staged, "w") as target:
            part = worksheet(source, title)
            doc = minidom.parseString(source.read(part))
            cell = next((c for c in doc.getElementsByTagNameNS("*", "c")
                         if c.getAttribute("r") == "A3"), None)
            if cell is None:
                raise ValueError("模板缺少市场调研 A3 单元格")
            set_cell(cell, "●竞品关键词反查 " + "/".join(asins))
            for info in source.infolist():
                data = doc.toxml(encoding="utf-8") if info.filename == part else source.read(info)
                target.writestr(copy(info), data)
        check = load_workbook(staged, rich_text=True)
        try:
            info = inspect_template(check)
            if info.market_sheet.title != title or info.asins != asins:
                raise ValueError("拓展流量词入口读到的 ASIN 与选取结果不一致")
        finally:
            check.close()
        staged.rename(output)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--ai-export", type=Path, required=True)
    parser.add_argument("--asin", required=True, help="主商品 ASIN")
    parser.add_argument("--scores", type=Path, help="Codex 提供的本批权重、判断依据和分项匹配度 JSON")
    parser.add_argument("--screening", type=Path, help="本批相关性清洗决定，绑定原表指纹及全部 ASIN")
    parser.add_argument("--count", type=int, default=9, choices=range(1, 10), help="另选竞品数量，主 ASIN 固定排第一")
    parser.add_argument("--review-dir", type=Path, help="本批主图对照页及商品字段输出目录")
    parser.add_argument("--inspect-asin", help="仅补查本批中难以判断的一款商品详情，可为主商品")
    parser.add_argument("--site", help="详情补查使用本批 AI 报告的站点")
    parser.add_argument("--template", type=Path)
    parser.add_argument("--output", type=Path)
    args = parser.parse_args()
    if args.inspect_asin and (not args.site or not args.review_dir or args.scores):
        parser.error("详情补查需提供 --site 和 --review-dir，与 --scores 分步执行")
    if bool(args.template) != bool(args.output) or (args.output and not args.scores):
        parser.error("写入副本需要同时提供 --scores、--template 和 --output")
    try:
        rows = read_candidates(args.ai_export)
        if args.inspect_asin:
            from keyword_backfill.product_detail import inspect_product

            primary, candidates = rank_candidates(rows, args.asin)
            target = args.inspect_asin.strip().upper()
            if target not in {r["asin"] for r in [primary, *candidates]}:
                raise ValueError("补查对象须为本批主商品或有效销量候选")
            result = inspect_product(target, args.site, args.review_dir / "details")
        elif not args.scores:
            primary, candidates = rank_candidates(rows, args.asin)
            if args.review_dir:
                result = review_pages(args.ai_export, args.review_dir, primary, candidates)
                result.update(main=primary["asin"], candidate_count=len(candidates))
            else:
                result = {"main": primary, "candidates": candidates}
        else:
            if not args.screening:
                raise ValueError('自动选款需先提供 --screening 本批相关性清洗决定')
            from product_screening import validate_screening
            from shared.research_workflow import sha
            screening = json.loads(args.screening.read_text(encoding='utf-8-sig'))
            cleaned = validate_screening(screening, [r['asin'] for r in rows], main=args.asin.strip().upper(),
                                         site=args.site or screening.get('site'), source_hash=sha(args.ai_export))
            review = json.loads(args.scores.read_text(encoding="utf-8-sig"))
            if not isinstance(review, dict) or review.get("main") != args.asin.strip().upper():
                raise ValueError("评分文件的主 ASIN 与本批不符")
            if "scores" in review and "matches" not in review:
                raise ValueError("旧评分文件使用固定分值，请按主商品重新确定权重并填写各项匹配度")
            result = select_asins(rows, args.asin, review.get("matches"), args.count,
                                  weights=review.get("weights"), weight_reason=review.get("weight_reason"),
                                  retained_asins=cleaned['retained_asins'],
                                  unscored_asins=review.get('excluded', {}))
            if args.output:
                if result["shortfall"] == args.count:
                    raise ValueError("没有可选相似竞品，未写入反查名单")
                write_template(args.template, args.output, result["keyword_asins"])
                result["workbook"] = str(args.output)
    except (OSError, ValueError) as exc:
        parser.error(str(exc))
    if not args.scores:
        result = {"dimensions": DIMENSIONS, "first_round_score": FIRST_ROUND_SCORE,
                  "review_guidance": REVIEW_GUIDANCE, **result}
    print(json.dumps(result, ensure_ascii=False, default=str))


if __name__ == "__main__":
    main()
