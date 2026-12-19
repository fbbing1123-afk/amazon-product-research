"""从卖家精灵 AI 竞品表选取拓展流量词 ASIN，按需写入调研模板副本。"""
from __future__ import annotations

import argparse
from copy import copy
import json
from pathlib import Path
import re
import tempfile
from xml.dom import minidom
from zipfile import ZipFile

from openpyxl import load_workbook

from append_main_product import set_cell, worksheet
from keyword_backfill.seller_sprite_keyword_tool import inspect_template, unique_asins


def read_candidates(path: Path) -> list[dict]:
    """按列名提取原始证据，保留行号，方便核对筛选结果。"""
    book = load_workbook(path, read_only=True, data_only=True)
    try:
        if "Competitor Analysis" not in book.sheetnames:
            raise ValueError("需要 AI 找竞品导出的 Competitor Analysis 工作表")
        rows = book["Competitor Analysis"].iter_rows(values_only=True)
        headers = [str(h or "").strip() for h in next(rows, ())]
        for field in ("ASIN", "父ASIN", "月销量"):
            if headers.count(field) != 1:
                raise ValueError(f"需要唯一的 {field} 列")
        result = []
        for number, values in enumerate(rows, 2):
            row = dict(zip(headers, values))
            asin = str(row.get("ASIN") or "").strip().upper()
            if not asin:
                continue
            parent = str(row.get("父ASIN") or "").strip().upper()
            if parent in {"-", "--", "N/A"}:
                parent = ""
            if not re.fullmatch(r"[A-Z0-9]{10}", asin) or (parent and not re.fullmatch(r"[A-Z0-9]{10}", parent)):
                raise ValueError(f"第 {number} 行 ASIN 或父ASIN 无效")
            result.append({
                "row": number, "asin": asin, "parent": parent,
                "sales": row.get("月销量"), "name": row.get("核心产品名"),
                "features": row.get("关键特征概括"), "tags": row.get("标签"),
            })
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


def select_asins(rows, main, related, count=5, include_main=True):
    """由当前 AI 先判断同类，脚本在该范围内按月销量取不同父体。"""
    if count < 1:
        raise ValueError("竞品数量须大于零")
    main = main.strip().upper()
    primary = [r for r in rows if r["asin"] == main]
    if len(primary) != 1:
        raise ValueError("需要唯一的主商品行，请核对 ASIN 或先补入主商品")
    related = {asin.strip().upper() for asin in related}
    unknown = related - {r["asin"] for r in rows}
    if unknown:
        raise ValueError(f"同类名单含本批表外 ASIN：{sorted(unknown)}")

    # 同一商品重复导出时，优先使用已知的父体关系。
    parents = {}
    for row in rows:
        asin, parent = row["asin"], row["parent"]
        if parent and parents.setdefault(asin, parent) != parent:
            raise ValueError(f"{asin} 对应多个父 ASIN，请核对原表")
    seen = {main, parents.get(main, main)}
    selected = [main] if include_main else []
    decisions = []
    ranked = []
    for row in rows:
        asin = row["asin"]
        sales = monthly_sales(row["sales"])
        detail = dict(row=row["row"], asin=asin, parent=parents.get(asin), sales=sales)
        decisions.append(detail)
        if asin == main:
            detail["reason"] = "主商品入选" if include_main else "仅作对照"
        elif parents.get(asin, asin) in seen or asin in seen:
            detail["reason"] = "主商品同父体"
        elif asin not in related:
            detail["reason"] = "未列为同类竞品"
        elif not sales:
            detail["reason"] = "月销量缺失、无效或为零"
        else:
            ranked.append(detail)

    # 稳定排序，月销量相同按导出行序；缺父体时仅按自身 ASIN 去重。
    for item in sorted(ranked, key=lambda d: -d["sales"]):
        asin = item["asin"]
        family = item["parent"] or asin
        if asin in seen or family in seen:
            item["reason"] = "重复 ASIN 或同父体"
        elif len(selected) >= count + int(include_main):
            item["reason"] = "超出选取数量"
        else:
            selected.append(asin)
            seen.update((asin, family))
            item["reason"] = "同类月销量入选"
    return {"keyword_asins": selected, "shortfall": count + int(include_main) - len(selected),
            "decisions": decisions}


def write_template(template: Path, output: Path, asins: list[str]) -> None:
    """只替换市场调研 A3，在提交副本前用实际反查入口核对名单。"""
    if output.exists() or output.suffix.lower() != ".xlsx":
        raise ValueError("输出必须是新的 .xlsx 文件")
    if not asins or unique_asins(asins) != asins:
        raise ValueError("反查名单为空、重复或 ASIN 格式错误")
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
    parser.add_argument("--related", nargs="+", help="当前 AI 判定的全部同类竞品 ASIN，省略时仅列出候选")
    parser.add_argument("--count", type=int, default=5, help="竞品数量，不含主商品")
    parser.add_argument("--exclude-main", action="store_true", help="只查竞品")
    parser.add_argument("--template", type=Path)
    parser.add_argument("--output", type=Path)
    args = parser.parse_args()
    if bool(args.template) != bool(args.output) or (args.output and not args.related):
        parser.error("写入副本需要同时提供 --related、--template 和 --output")
    try:
        rows = read_candidates(args.ai_export)
        if not args.related:
            result = {"main": args.asin, "candidates": rows}
        else:
            result = select_asins(rows, args.asin, args.related, args.count, not args.exclude_main)
            if args.output:
                if result["shortfall"] == args.count:
                    raise ValueError("没有可选同类竞品，未写入反查名单")
                write_template(args.template, args.output, result["keyword_asins"])
                result["workbook"] = str(args.output)
    except (OSError, ValueError) as exc:
        parser.error(str(exc))
    print(json.dumps(result, ensure_ascii=False, default=str))


if __name__ == "__main__":
    main()
