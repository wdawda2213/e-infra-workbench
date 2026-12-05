# -*- coding: utf-8 -*-
"""命令行一键运行：接口极速扫描 → 对比历史快照 → 生成 HTML 日报 + Excel 台账 + 群播报。"""
import argparse
import json
import sys
import time
from pathlib import Path

import sgcc_env
from sgcc_core import EjiJian, log
from diff_engine import analyze_diff, build_chat_brief
from radar_report import export_diff_excel, export_diff_html
import snapshot_store


def run_once(
    account: str = "",
    password: str = "",
    unit: str = "外部单位",
    out_dir=None,
    base_snapshot=None,
    concurrency: int = 10,
    browser_kind: str = "auto",
    on_progress=None,
    offline_new_json=None,
) -> dict:
    """执行一次扫描与异动分析，返回报告路径与摘要。"""
    cfg_path = sgcc_env.data_dir() / "config.json"
    cfg = {}
    if cfg_path.exists():
        try:
            cfg = json.loads(cfg_path.read_text(encoding="utf-8-sig"))
        except Exception:
            cfg = {}

    account = account or cfg.get("account", "")
    password = password or cfg.get("password", "")
    unit = unit or cfg.get("unit", "外部单位")
    out_dir = Path(out_dir) if out_dir else (sgcc_env.default_output_dir() / "班组异动日报")
    out_dir.mkdir(parents=True, exist_ok=True)

    # 确定历史基准快照
    snaps_before = snapshot_store.list_snapshots()
    old_path = Path(base_snapshot) if base_snapshot else (snaps_before[0] if snaps_before else None)

    if offline_new_json:
        new_teams = snapshot_store.load_snapshot(offline_new_json)
        new_label = snapshot_store.snapshot_label(offline_new_json)
        new_snap_path = Path(offline_new_json)
    else:
        if not account or not password:
            raise RuntimeError("请先填写账号和密码。")
        with EjiJian(
            account=account,
            password=password,
            unit=unit,
            headless=False,
            browser_kind=browser_kind,
            concurrency=concurrency,
            on_progress=on_progress,
        ) as ej:
            if not ej.ensure_login():
                raise RuntimeError("登录失败，请检查账号密码或单位。")
            new_teams = ej.crawl(out_json=sgcc_env.data_dir() / "last_raw.json")
        new_snap_path = snapshot_store.save_snapshot(new_teams)
        new_label = snapshot_store.snapshot_label(new_snap_path)

    if old_path and old_path.exists():
        old_teams = snapshot_store.load_snapshot(old_path)
        old_label = snapshot_store.snapshot_label(old_path)
    else:
        old_teams = new_teams
        old_label = "首次建档基准"

    report = analyze_diff(old_teams, new_teams, old_label=old_label, new_label=new_label)
    brief = build_chat_brief(report)

    ts = time.strftime("%Y%m%d_%H%M%S")
    html_path = export_diff_html(report, out_dir / f"班组异动日报_{ts}.html")
    xlsx_path = export_diff_excel(report, out_dir / f"班组异动台账_{ts}.xlsx")
    txt_path = out_dir / f"班组异动播报_{ts}.txt"
    txt_path.write_text(brief, encoding="utf-8")

    return {
        "report": report,
        "brief": brief,
        "html_path": str(html_path),
        "xlsx_path": str(xlsx_path),
        "txt_path": str(txt_path),
        "snapshot_path": str(new_snap_path),
    }


def main():
    parser = argparse.ArgumentParser(description="e基建2.0 班组人员每日异动雷达")
    parser.add_argument("-a", "--account", default="", help="账号（默认读 config.json）")
    parser.add_argument("-p", "--password", default="", help="密码（默认读 config.json）")
    parser.add_argument("-u", "--unit", default="外部单位", help="单位")
    parser.add_argument("-o", "--out-dir", default="", help="报告输出目录")
    parser.add_argument("--base", default="", help="指定历史基准快照 JSON 路径")
    parser.add_argument("--offline-new", default="", help="离线模式：指定新快照 JSON 直接对比")
    parser.add_argument("-c", "--concurrency", type=int, default=10, help="接口并发数")
    args = parser.parse_args()

    res = run_once(
        account=args.account,
        password=args.password,
        unit=args.unit,
        out_dir=args.out_dir or None,
        base_snapshot=args.base or None,
        concurrency=args.concurrency,
        offline_new_json=args.offline_new or None,
    )
    print(res["brief"])
    print("\n--- 生成文件 ---")
    print("HTML 日报:", res["html_path"])
    print("Excel台账:", res["xlsx_path"])
    print("群播报文本:", res["txt_path"])


if __name__ == "__main__":
    main()
