# -*- coding: utf-8 -*-
"""历史班组快照存储管理（按时间戳保存，支持自动取上次快照对比）。"""
import json
import time
from pathlib import Path

import sgcc_env


def snapshots_dir() -> Path:
    d = sgcc_env.data_dir() / "radar_snapshots"
    d.mkdir(parents=True, exist_ok=True)
    return d


def list_snapshots() -> list:
    """按时间倒序返回所有历史快照 Path 列表。"""
    return sorted(snapshots_dir().glob("*.json"), key=lambda p: p.name, reverse=True)


def save_snapshot(teams: list, tag: str = "") -> Path:
    ts = time.strftime("%Y-%m-%d_%H%M%S")
    name = f"{ts}_{tag}.json" if tag else f"{ts}.json"
    p = snapshots_dir() / name
    p.write_text(json.dumps(teams, ensure_ascii=False, indent=1), encoding="utf-8")
    return p


def load_snapshot(path) -> list:
    return json.loads(Path(path).read_text(encoding="utf-8-sig"))


def snapshot_label(path) -> str:
    p = Path(path)
    stem = p.stem
    # 2026-11-27_162500 -> 2026-11-27 16:25:00
    if len(stem) >= 17 and stem[10] == "_":
        return f"{stem[:10]} {stem[11:13]}:{stem[13:15]}:{stem[15:17]}{stem[17:]}"
    return stem
