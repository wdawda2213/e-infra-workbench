# -*- coding: utf-8 -*-
"""路径、配置与环境自检工具。"""
import os
import sys
from pathlib import Path


def app_dir() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


def data_dir() -> Path:
    base = os.environ.get("LOCALAPPDATA") or str(Path.home())
    d = Path(base) / "SGCCKanban"
    d.mkdir(parents=True, exist_ok=True)
    return d


def desktop_dir() -> Path:
    d = Path.home() / "Desktop"
    return d if d.exists() else Path.home()


def default_output_dir() -> Path:
    return desktop_dir()


def check_environment() -> dict:
    from sgcc_browser import detect_browsers

    res = {
        "app_dir": str(app_dir()),
        "data_dir": str(data_dir()),
        "default_out": str(default_output_dir()),
        "python": "内置运行环境（免安装）" if getattr(sys, "frozen", False) else sys.version.split()[0],
        "playwright": False,
        "openpyxl": "",
        "browsers": [],
        "ok": False,
    }
    try:
        import playwright  # noqa: F401
        res["playwright"] = True
    except Exception:
        res["playwright"] = False

    try:
        import openpyxl
        res["openpyxl"] = getattr(openpyxl, "__version__", "已安装")
    except Exception:
        res["openpyxl"] = ""

    res["browsers"] = detect_browsers()
    res["ok"] = bool(res["playwright"] and res["openpyxl"] and res["browsers"])
    return res


def format_report(rep: dict) -> str:
    lines = [
        "=========== 运行环境自检 ===========",
        f"程序目录    : {rep['app_dir']}",
        f"配置/缓存   : {rep['data_dir']}",
        f"默认保存位置: {rep['default_out']}",
        f"Python      : {rep['python']}",
        f"依赖 playwright: {'已安装' if rep['playwright'] else '缺失'}",
        f"依赖 openpyxl  : {rep['openpyxl'] or '缺失'}",
        "可用浏览器  :",
    ]
    if rep["browsers"]:
        for b in rep["browsers"]:
            lines.append(f"   - {b['name']} [{b['kind']}] {b['path']}")
    else:
        lines.append("   （未检测到 Chrome / Edge）")
    lines.append("结论：环境正常，可以直接使用" if rep["ok"] else "结论：环境存在缺失项，请按提示修复")
    return "\n".join(lines)
