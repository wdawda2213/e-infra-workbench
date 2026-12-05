import copy
import json
import os
import re
import sys


DEFAULT_CONFIG = {
    "project_prefix": "攀西特工程2标",
    "image_width_cm": 11.0,
    "image_height_cm": 9.0,
    "weather_width_cm": 15.60,
    "weather_height_cm": 9.57,
    "clean_unused_media": True,
    "tower_rules": [
        {"start": "1L070", "end": "2L027", "unit": "钜强"},
        {"start": "1R067", "end": "2R027", "unit": "武翔"},
        {"start": "2R028", "end": "2R071", "unit": "安凯"},
        {"start": "2L028", "end": "2L075", "unit": "升辉"},
    ],
    "cross_zone_rules": [
        {"units": ["安凯", "升辉"], "result": "安凯"},
        {"units": ["武翔", "钜强"], "result": "武翔"},
    ],
    "suodao_leaders": [
        "沙马史布",
        "覃光辉",
        "李宗平",
        "倪建华",
        "苟元成",
        "鲁月",
        "陶会强",
        "柳金飞",
    ],
}


def get_app_dir() -> str:
    """Return directory containing the executable (when frozen) or main script."""
    if getattr(sys, "frozen", False):
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def get_config_path() -> str:
    return os.path.join(get_app_dir(), "config.json")


def load_config() -> dict:
    cfg = copy.deepcopy(DEFAULT_CONFIG)
    path = get_config_path()
    if os.path.exists(path):
        try:
            with open(path, "r", encoding="utf-8") as f:
                user_cfg = json.load(f)
            if isinstance(user_cfg, dict):
                for k in cfg:
                    if k in user_cfg:
                        cfg[k] = user_cfg[k]
        except Exception:
            pass
    return cfg


def save_config(cfg: dict) -> str:
    path = get_config_path()
    with open(path, "w", encoding="utf-8") as f:
        json.dump(cfg, f, ensure_ascii=False, indent=2)
    return path


def parse_tower_code(code: str):
    """Parse tower code like '1L070' -> ('L', 1070)."""
    m = re.match(r"^\s*(\d+)\s*([LRlr])\s*(\d+)\s*$", str(code or ""))
    if not m:
        return None
    line = int(m.group(1))
    side = m.group(2).upper()
    num = int(m.group(3))
    return side, line * 1000 + num


def match_tower_unit(tower: str, cfg: dict) -> str:
    parsed = parse_tower_code(tower)
    if not parsed:
        return "未知"
    side, val = parsed
    for rule in cfg.get("tower_rules", []):
        s_parsed = parse_tower_code(rule.get("start", ""))
        e_parsed = parse_tower_code(rule.get("end", ""))
        if not s_parsed or not e_parsed:
            continue
        if s_parsed[0] == side and e_parsed[0] == side:
            lo, hi = min(s_parsed[1], e_parsed[1]), max(s_parsed[1], e_parsed[1])
            if lo <= val <= hi:
                return str(rule.get("unit", "")).strip() or "未知"
    return "未知"


def resolve_units(towers: list[str], cfg: dict) -> tuple[str, bool, str]:
    """
    Resolve a list of tower codes to a final unit string.
    Returns: (final_unit, is_cross_zone, note)
    """
    units = []
    for t in towers:
        u = match_tower_unit(t, cfg)
        if u not in units:
            units.append(u)

    if not units:
        return "未知", False, "未识别到塔号"
    if len(units) == 1:
        return units[0], False, ""

    # 多个归属单位 -> 按跨区规则归并
    unit_set = set(u for u in units if u != "未知")
    for rule in cfg.get("cross_zone_rules", []):
        rule_set = set(rule.get("units", []))
        if rule_set and unit_set == rule_set:
            res = str(rule.get("result", "")).strip()
            if res:
                return res, True, f"跨区({'/'.join(units)})→已按规则归为{res}"

    # 若未命中自定义跨区规则，尝试子集/包含匹配
    for rule in cfg.get("cross_zone_rules", []):
        rule_set = set(rule.get("units", []))
        if rule_set and rule_set.issubset(unit_set):
            res = str(rule.get("result", "")).strip()
            if res:
                return res, True, f"跨区({'/'.join(units)})→已按规则归为{res}"

    joined = "/".join(units)
    return joined, True, f"跨区({joined})，无对应归并规则"
