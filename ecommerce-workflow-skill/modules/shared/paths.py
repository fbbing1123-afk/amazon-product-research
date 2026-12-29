from __future__ import annotations

import os
from pathlib import Path


def filesystem_path(path: str | Path) -> Path:
    """长目录使用 Windows 扩展路径，保留下载原名且不依赖系统长路径开关。"""
    target = Path(path).expanduser().resolve()
    value = str(target)
    if os.name == 'nt' and len(value) >= 240 and not value.startswith('\\\\?\\'):
        value = ('\\\\?\\UNC\\' + value[2:]) if value.startswith('\\\\') else ('\\\\?\\' + value)
        return Path(value)
    return target


def ensure_dir(path: str | Path) -> Path:
    target = Path(path).expanduser().resolve()
    target.mkdir(parents=True, exist_ok=True)
    return target


def resolve_existing_file(path: str | Path, label: str) -> Path:
    target = Path(path).expanduser().resolve()
    if not target.exists():
        raise FileNotFoundError(f"{label} not found: {target}")
    if not target.is_file():
        raise FileNotFoundError(f"{label} is not a file: {target}")
    return target
