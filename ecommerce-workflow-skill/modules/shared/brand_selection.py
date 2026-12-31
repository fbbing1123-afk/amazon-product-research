"""按品牌数量和月销量补充竞品 ASIN，并生成竞品分析页的品牌排名标签。"""
from __future__ import annotations

import re
from collections import defaultdict
from typing import Any, Iterable

from shared.marketplaces import parse_market_number, parse_amazon_rating


PLACEHOLDER_BRANDS = {
    "",
    "/",
    "-",
    "--",
    "n/a",
    "na",
    "none",
    "null",
    "其他",
    "其它",
    "未知",
    "页面未明确品牌",
}


def normalize_brand(value: Any) -> str | None:
    """清理品牌文本，并过滤无法用于品牌排名的占位值。"""
    text = re.sub(r"\s+", " ", str(value or "")).strip()
    return None if text.casefold() in PLACEHOLDER_BRANDS else text


def sales_value(value: Any) -> float | None:
    """把月销量转换为可比较的数字，不能确认的值保留为空。"""
    if value is None:
        return None
    text = str(value).strip().replace("，", ",").replace(" ", "")
    if not re.fullmatch(r"(?:\d+|\d{1,3}(?:,\d{3})+)(?:\.\d+)?", text):
        return None
    return float(text.replace(",", ""))


def _row_value(row: dict[str, Any], *keys: str) -> Any:
    """从不同来源的商品记录中读取同一字段。"""
    for key in keys:
        if key in row and row[key] not in (None, ""):
            return row[key]
    return None


def competitor_ineligibility(row: dict[str, Any]) -> str | None:
    """自动竞品必须有正月销量和有效五星评分，评论数量不代替星级。"""
    sales = sales_value(_row_value(row, "sales", "月销量", "monthly_sales"))
    if sales is None or sales <= 0:
        return "月销量缺失或不大于零"
    value = _row_value(row, "rating", "评分")
    rating = parse_market_number(value)
    if rating is None:
        rating = parse_amazon_rating(value)
    if rating is None or not 0 < rating <= 5:
        return "亚马逊星级评分缺失或无效"
    return None


def select_top_brand_asins(rows: Iterable[dict[str, Any]], top_n: int = 3, *,
                          eligible_asins: Iterable[str] | None = None) -> dict[str, Any]:
    """取数量前三和销量前三品牌，并为每个品牌选择月销量最高的 ASIN。

    rows 中至少应包含 asin/ASIN；品牌和月销量支持 AI 竞品表、数据源表的中英文别名。
    同指标时沿用数据源行顺序，避免每次运行结果跳动。
    """
    allowed = set(eligible_asins) if eligible_asins is not None else None
    groups: dict[str, list[dict[str, Any]]] = defaultdict(list)
    unique_rows: dict[str, dict[str, Any]] = {}
    for index, raw in enumerate(rows):
        row = dict(raw)
        asin = str(_row_value(row, "asin", "ASIN") or "").strip().upper()
        brand = normalize_brand(_row_value(row, "brand", "品牌"))
        if not asin or not brand:
            continue
        row["asin"] = asin
        row["brand"] = brand
        row["sales"] = sales_value(_row_value(row, "sales", "月销量", "monthly_sales"))
        row["row"] = row.get("row", index + 1)
        previous = unique_rows.get(asin)
        if previous is None:
            unique_rows[asin] = row
            continue
        # 同一 ASIN 只计一次，后续重复行仅用于补齐首行缺失字段。
        if previous.get("brand") is None and row.get("brand") is not None:
            previous["brand"] = row["brand"]
        if previous.get("sales") is None and row.get("sales") is not None:
            previous["sales"] = row["sales"]

    for row in unique_rows.values():
        groups[row["brand"]].append(row)

    if not groups:
        return {"quantity": [], "sales": [], "asins": [], "labels": {}, "brands": {}}

    summaries = []
    for brand, items in groups.items():
        summaries.append({
            "brand": brand,
            "count": len(items),
            "sales_total": sum(item["sales"] or 0 for item in items),
            "first_row": min(item["row"] for item in items),
            "items": items,
        })

    quantity_ranked = sorted(summaries, key=lambda item: (-item["count"], item["first_row"]))
    sales_ranked = sorted(summaries, key=lambda item: (-item["sales_total"], item["first_row"]))
    quantity_top = quantity_ranked[:top_n]
    sales_top = sales_ranked[:top_n]

    rank_by_brand: dict[str, dict[str, int]] = {}
    for rank, summary in enumerate(quantity_top, 1):
        rank_by_brand.setdefault(summary["brand"], {})["quantity"] = rank
    for rank, summary in enumerate(sales_top, 1):
        rank_by_brand.setdefault(summary["brand"], {})["sales"] = rank

    selected_rows: list[dict[str, Any]] = []
    selected_asins: set[str] = set()
    labels: dict[str, str] = {}
    brand_details: dict[str, dict[str, Any]] = {}
    for summary in summaries:
        brand = summary["brand"]
        ranks = rank_by_brand.get(brand)
        if not ranks:
            continue
        # 品牌排名使用完整清洗样本，代表款另外遵守竞品资格，不用第四名品牌顶替。
        eligible = [item for item in summary["items"] if allowed is None or item["asin"] in allowed]
        representative = sorted(
            eligible,
            key=lambda item: (item["sales"] is None, -(item["sales"] or 0), item["row"]),
        )
        asin = representative[0]["asin"] if representative else None
        if asin is not None and asin not in selected_asins:
            selected_rows.append(representative[0])
            selected_asins.add(asin)
        parts = []
        rank_words = ("零", "一", "二", "三", "四", "五", "六", "七", "八", "九", "十")
        if "quantity" in ranks:
            parts.append(f"数量占比第{rank_words[ranks['quantity']]}")
        if "sales" in ranks:
            parts.append(f"月销量占比第{rank_words[ranks['sales']]}")
        if asin is not None:
            labels[asin] = f"{brand}（{'/'.join(parts)}）"
        brand_details[brand] = {
            "quantity_rank": ranks.get("quantity"),
            "sales_rank": ranks.get("sales"),
            "representative_asin": asin,
            "count": summary["count"],
            "sales_total": summary["sales_total"],
        }
        if asin is None:
            brand_details[brand]["reason"] = "本品牌没有满足正月销量、有效亚马逊星级和可用分析资料条件的代表款"

    selected_rows.sort(
        key=lambda item: (item["sales"] is None, -(item["sales"] or 0), item["row"])
    )
    return {
        "quantity": [item["brand"] for item in quantity_top],
        "sales": [item["brand"] for item in sales_top],
        "asins": [item["asin"] for item in selected_rows],
        "labels": labels,
        "brands": brand_details,
    }


def sort_asins_by_monthly_sales(asins: Iterable[str], products: dict[str, dict[str, Any]]) -> list[str]:
    """按商品月销量降序排列 ASIN，缺失销量排在末尾并保持原顺序。"""
    original = list(dict.fromkeys(str(asin).strip().upper() for asin in asins if str(asin).strip()))
    positions = {asin: index for index, asin in enumerate(original)}

    def key(asin: str) -> tuple[bool, float, int]:
        record = products.get(asin, {}) or {}
        value = sales_value(_row_value(record, "sales", "月销量", "monthly_sales"))
        return (value is None, -(value or 0), positions[asin])

    return sorted(original, key=key)


def deduplicate_competitor_brands(
    asins: Iterable[str], products: dict[str, dict[str, Any]], *, main_asin: str,
    main_occupies_brand: bool = True,
) -> list[str]:
    """合并自动名单后同品牌只留最高销量款，主商品始终额外保留。

    品牌代表款已在调用方加入，因此其销量高于同品牌的其它候选。
    未知品牌不合并，以免把无法确认品牌的不同商品误删。
    主商品缺少竞品资格时，可由调用方指定不占该品牌合格代表名额。
    """
    main_asin = str(main_asin).strip().upper()
    ordered = sort_asins_by_monthly_sales(asins, products)
    selected, seen = [], set()
    for asin in ordered:
        brand = normalize_brand(_row_value(products.get(asin, {}), "brand", "品牌"))
        key = brand.casefold() if brand else None
        if key is None or key not in seen or asin == main_asin:
            selected.append(asin)
            if key is not None and (asin != main_asin or main_occupies_brand):
                seen.add(key)
    return selected
