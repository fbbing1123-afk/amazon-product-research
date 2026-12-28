"""统一竞品卖点的条目处理和中文校验，供写表及最终验收共同使用。"""
from __future__ import annotations

import re
from typing import Any


def normalize_selling_points(value: Any) -> list[str]:
    """把列表及换行文本展开为真实条目，避免同一项中的英文续行漏检。"""
    if value is None:
        return []
    items = value if isinstance(value, (list, tuple)) else [value]
    return [line.strip() for item in items if item is not None
            for line in str(item).splitlines() if line.strip()]


def validate_chinese_selling_points(points: list[str], asin: str) -> None:
    """逐条要求中文总结，数字、型号和材料英文可作为中文条目的补充。"""
    invalid = [index for index, point in enumerate(points, 1)
               if not re.search(r"[\u4e00-\u9fff]", point)]
    if invalid:
        numbers = "、".join(str(index) for index in invalid)
        raise ValueError(f"{asin}的产品卖点必须逐条整理为中文，第{numbers}条不能直接粘贴英文Listing原文")
