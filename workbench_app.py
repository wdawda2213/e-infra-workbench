# -*- coding: utf-8 -*-
"""
e基建 2.0 · 工程智慧工作台（全功能聚合 + 静默后台引擎 + WebView2 现代界面）
========================================================================
聚合五大核心工程效率工具：
  1. 日计划全自动审批（纯后端加密接口、自动选监理项目部、12类工序词库、运输豁免、同票分批对账）
  2. 班组数据极速导出（10并发加密接口秒级导出全量班组与岗位名单）
  3. 班组人员每日异动雷达（历史快照对比、新增/退出/调岗/跨班组流动分析）
  4. 站班会照片自动抓取 & 填入日报（AI 多人合影识别、挑图画廊、一键填 Word）
  5. 攀西2标日报自动化工具（一键唤起完整日报生成器）
"""
import atexit
import datetime
import json
import os
import subprocess
import sys
import threading
import time
import traceback
from pathlib import Path

# 确保 modules 目录在 sys.path 中
if getattr(sys, "frozen", False):
    APP_ROOT = Path(sys._MEIPASS)
    EXE_DIR = Path(sys.executable).resolve().parent
else:
    APP_ROOT = Path(__file__).resolve().parent
    EXE_DIR = APP_ROOT

MOD_DIR = APP_ROOT / "modules"
if str(MOD_DIR) not in sys.path:
    sys.path.insert(0, str(MOD_DIR))

import sgcc_env
import sgcc_core
from sgcc_core import EjiJian, log as core_log
from plan_matcher import RuleConfig
from daily_plan_core import fetch_ejijian_daily_tickets, run_daily_plan_approval
from sgcc_export import export_excel
import snapshot_store
import run_radar
from zbh_fetcher import fetch_and_pick_zbh_photos
from word_filler import fill_word_report
from px_report.config import DEFAULT_CONFIG as PX_DEFAULT_CFG
from px_report.plan_parser import parse_plan_excel
from px_report.station_parser import parse_station_excel
from px_report.weather_fetcher import fetch_weather_screenshots
from px_report.word_builder import build_daily_report
from report_sys_core import (
    DEFAULT_BASE_URL as RS_DEFAULT_URL,
    ReportRuleConfig,
    ReportSysClient,
    fetch_daily_plan_people,
    generate_verify_template,
    run_report_sys_approval,
)
import yjt_core

CFG_FILE = sgcc_env.data_dir() / "config.json"
WORKBENCH_LOG = sgcc_env.data_dir() / "workbench.log"


def _load_cfg() -> dict:
    if CFG_FILE.exists():
        try:
            return json.loads(CFG_FILE.read_text(encoding="utf-8-sig"))
        except Exception:
            pass
    return {}


def _save_cfg(patch: dict) -> dict:
    cfg = _load_cfg()
    cfg.update(patch)
    CFG_FILE.parent.mkdir(parents=True, exist_ok=True)
    CFG_FILE.write_text(json.dumps(cfg, ensure_ascii=False, indent=2), encoding="utf-8")
    return cfg


def _copy_clipboard(text: str) -> bool:
    try:
        import tkinter as tk
        r = tk.Tk()
        r.withdraw()
        r.clipboard_clear()
        r.clipboard_append(text)
        r.update()
        r.destroy()
        return True
    except Exception:
        try:
            p = subprocess.Popen(["clip"], stdin=subprocess.PIPE, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
            p.communicate(text.encode("utf-16le"))
            return True
        except Exception:
            return False


class WorkbenchAPI:
    """暴露给前端 WebView2 的 Python 桥接 API。"""

    def __init__(self):
        self._window = None
        self._lock = threading.Lock()
        self._running = False
        self._task_kind = ""
        self._progress = 0
        self._status = "就绪"
        self._logs = []
        self._result = None
        self._error = None
        self._browser_state = "idle"   # idle | warming | ready | error
        self._browser_msg = "待启动"

        cfg = _load_cfg()
        sgcc_core.DEFAULT_SILENT = bool(cfg.get("silent_browser", True))
        sgcc_core.PERSISTENT_BROWSER = True
        self._rs_client = ReportSysClient(
            base_url=cfg.get("rs_url", RS_DEFAULT_URL),
            token=cfg.get("rs_token", ""),
        )
        atexit.register(sgcc_core.shutdown_resident_browser)
        atexit.register(yjt_core.shutdown_yjt_browser)

    def bind_window(self, win):
        self._window = win
        try:
            def _on_closed():
                sgcc_core.shutdown_resident_browser()
                yjt_core.shutdown_yjt_browser()
            win.events.closed += _on_closed
        except Exception:
            pass
        # 打开软件即在后台自动拉起常驻静默浏览器并预登录，后续全部模块秒级响应
        threading.Thread(target=self._prewarm_browser, daemon=True).start()

    def _prewarm_browser(self):
        cfg = _load_cfg()
        acc = str(cfg.get("account") or "").strip()
        pwd = str(cfg.get("password") or "")
        unit = str(cfg.get("unit") or "外部单位").strip() or "外部单位"
        if not acc or not pwd:
            self._browser_state = "idle"
            self._browser_msg = "未配置账号"
            return
        with self._lock:
            if self._running:
                return
            self._running = True
            self._browser_state = "warming"
            self._browser_msg = "正在静默预登录…"
            self._status = "后台常驻浏览器正在静默预登录 e基建 2.0…"
            self._progress = 15
        try:
            with EjiJian(account=acc, password=pwd, unit=unit, headless=False) as ej:
                ok = ej.ensure_login()
            with self._lock:
                if ok:
                    self._browser_state = "ready"
                    self._browser_msg = "常驻已登录"
                    self._status = "后台浏览器已常驻就绪（全模块秒级响应）"
                    self._progress = 100
                else:
                    self._browser_state = "error"
                    self._browser_msg = "预登录失败"
                    self._status = "后台预登录失败，请检查账号密码或网络"
                self._running = False
        except Exception as e:
            self._emit_log(f"后台预登录提示：{e}")
            with self._lock:
                self._browser_state = "error"
                self._browser_msg = "待重试"
                self._status = f"后台预登录异常（不影响手动触发）：{e}"
                self._running = False

    def _make_progress_cb(self, base_pct: int, span_pct: int, default_label: str):
        """兼容各子模块 2~6 个位置参数的通用进度回调，彻底杜绝参数个数不匹配报错。"""
        def _cb(*args, **kwargs):
            pct = base_pct
            msg = default_label
            if len(args) >= 3 and isinstance(args[1], (int, float)) and isinstance(args[2], (int, float)) and args[2] > 0:
                pct = base_pct + int(span_pct * min(1.0, max(0.0, args[1] / args[2])))
                msg = (str(args[3]) if len(args) >= 4 and args[3] else f"{default_label} ({int(args[1])}/{int(args[2])})")
            elif len(args) >= 3 and isinstance(args[1], (int, float)) and isinstance(args[2], str):
                pct = int(args[1])
                msg = args[2]
            elif len(args) >= 2 and isinstance(args[1], str):
                msg = args[1]
            elif len(args) == 1 and isinstance(args[0], str):
                msg = args[0]
            self._set_progress(pct, msg)
        return _cb

    def _emit_log(self, msg: str):
        ts = time.strftime("%H:%M:%S")
        line = f"[{ts}] {msg}"
        with self._lock:
            self._logs.append(line)
            if len(self._logs) > 200:
                self._logs = self._logs[-200:]
        try:
            with open(WORKBENCH_LOG, "a", encoding="utf-8") as f:
                f.write(line + "\n")
        except Exception:
            pass

    def _set_progress(self, pct: int, msg: str):
        with self._lock:
            self._progress = max(0, min(100, int(pct)))
            self._status = str(msg)
        self._emit_log(str(msg))

    def get_init_state(self) -> dict:
        cfg = _load_cfg()
        today = time.strftime("%Y-%m-%d")
        tomorrow = (datetime.date.today() + datetime.timedelta(days=1)).strftime("%Y-%m-%d")
        snaps = []
        try:
            for p in snapshot_store.list_snapshots()[:20]:
                snaps.append({"path": str(p), "label": snapshot_store.snapshot_label(p)})
        except Exception:
            pass
        return {
            "account": cfg.get("account", ""),
            "password": cfg.get("password", "") if cfg.get("remember_pwd", True) else "",
            "unit": cfg.get("unit", "外部单位"),
            "remember_pwd": bool(cfg.get("remember_pwd", True)),
            "silent_browser": bool(cfg.get("silent_browser", True)),
            "concurrency": int(cfg.get("concurrency", 10) or 10),
            "daily_plan_table": cfg.get("daily_plan_table", ""),
            "dp_blacklist": cfg.get("dp_blacklist", ""),
            "out_dir": cfg.get("out_dir", str(sgcc_env.default_output_dir())),
            "radar_out_dir": cfg.get("radar_out_dir", str(sgcc_env.default_output_dir() / "班组异动日报")),
            "zbh_template": cfg.get("zbh_template", ""),
            "zbh_out_dir": cfg.get("zbh_out_dir", str(sgcc_env.default_output_dir() / "站班会照片输出")),
            "zbh_min_persons": int(cfg.get("zbh_min_persons", 5) or 5),
            "px_tpl": cfg.get("px_tpl", ""),
            "px_plan": cfg.get("px_plan", ""),
            "px_station": cfg.get("px_station", ""),
            "px_out_dir": cfg.get("px_out_dir", str(sgcc_env.default_output_dir() / "攀西2标日报")),
            "px_weather": cfg.get("px_weather", "晴"),
            "rs_url": cfg.get("rs_url", RS_DEFAULT_URL),
            "rs_account": cfg.get("rs_account", ""),
            "rs_password": cfg.get("rs_password", ""),
            "rs_approver": cfg.get("rs_approver", ""),
            "rs_section_id": cfg.get("rs_section_id", ""),
            "rs_table": cfg.get("rs_table", ""),
            "rs_link_ejijian": bool(cfg.get("rs_link_ejijian", True)),
            "yjt_account": cfg.get("yjt_account", ""),
            "yjt_password": cfg.get("yjt_password", ""),
            "today": today,
            "tomorrow": tomorrow,
            "snapshots": snaps,
        }

    def save_settings(self, data: dict) -> dict:
        old_cfg = _load_cfg()
        silent = bool(data.get("silent_browser", True))
        sgcc_core.DEFAULT_SILENT = silent
        patch = {
            "account": str(data.get("account") or "").strip(),
            "unit": str(data.get("unit") or "外部单位").strip() or "外部单位",
            "remember_pwd": bool(data.get("remember_pwd", True)),
            "silent_browser": silent,
            "concurrency": int(data.get("concurrency") or old_cfg.get("concurrency") or 10),
        }
        if patch["remember_pwd"]:
            patch["password"] = str(data.get("password") or "")
        else:
            patch["password"] = ""
        _save_cfg(patch)

        creds_changed = (
            patch["account"] != str(old_cfg.get("account") or "").strip()
            or patch["password"] != str(old_cfg.get("password") or "")
            or patch["unit"] != str(old_cfg.get("unit") or "外部单位").strip()
        )
        reconnected = False
        if (data.get("reconnect") or creds_changed) and patch["account"] and patch["password"]:
            with self._lock:
                busy = self._running
            if not busy:
                sgcc_core.shutdown_resident_browser()
                self._browser_state = "warming"
                self._browser_msg = "正在重连…"
                threading.Thread(target=self._prewarm_browser, daemon=True).start()
                reconnected = True
        return {"ok": True, "silent_browser": silent, "reconnected": reconnected}

    def set_silent(self, enabled: bool) -> dict:
        with self._lock:
            if self._running:
                return {"ok": False, "msg": "后台任务/预登录正在进行中，请等待几秒完成后再切换静默模式。", "silent_browser": sgcc_core.DEFAULT_SILENT}
        sgcc_core.DEFAULT_SILENT = bool(enabled)
        _save_cfg({"silent_browser": bool(enabled)})
        # 切换静默/前台显示时优雅重启常驻浏览器使其立即生效
        sgcc_core.shutdown_resident_browser()
        self._browser_state = "idle"
        self._browser_msg = "切换中…"
        threading.Thread(target=self._prewarm_browser, daemon=True).start()
        return {"ok": True, "silent_browser": bool(enabled)}

    def pick_file(self, title: str = "选择文件", kind: str = "excel") -> str:
        if not self._window:
            return ""
        import webview
        ft_map = {
            "excel": ("施工计划表格 (*.xlsx;*.csv)", "所有文件 (*.*)"),
            "word": ("Word 文档 (*.docx)", "所有文件 (*.*)"),
            "all": ("所有文件 (*.*)",),
        }
        res = self._window.create_file_dialog(
            webview.OPEN_DIALOG,
            allow_multiple=False,
            file_types=ft_map.get(kind, ft_map["all"]),
        )
        if res and len(res) > 0:
            return str(res[0])
        return ""

    def pick_folder(self, title: str = "选择文件夹") -> str:
        if not self._window:
            return ""
        import webview
        res = self._window.create_file_dialog(webview.FOLDER_DIALOG)
        if res and len(res) > 0:
            return str(res[0])
        return ""

    def open_path(self, path: str) -> dict:
        p = str(path or "").strip()
        if not p or not os.path.exists(p):
            return {"ok": False, "msg": f"路径不存在：{p}"}
        try:
            os.startfile(p)
            return {"ok": True}
        except Exception as e:
            return {"ok": False, "msg": str(e)}

    def copy_text(self, text: str) -> dict:
        ok = _copy_clipboard(str(text or ""))
        return {"ok": ok}

    def poll_task(self) -> dict:
        with self._lock:
            return {
                "running": self._running,
                "kind": self._task_kind,
                "progress": self._progress,
                "status": self._status,
                "browser_state": self._browser_state,
                "browser_msg": self._browser_msg,
                "logs": self._logs[-40:],
                "result": self._result,
                "error": self._error,
            }

    def _launch_bg(self, kind: str, fn):
        with self._lock:
            if self._running:
                return {"ok": False, "msg": "当前有任务正在后台运行，请稍候完成。"}
            self._running = True
            self._task_kind = kind
            self._progress = 5
            self._status = "正在启动任务…"
            self._result = None
            self._error = None

        def _worker():
            try:
                res = fn()
                with self._lock:
                    self._result = res
                    self._progress = 100
                    self._running = False
            except Exception as e:
                tb = traceback.format_exc()
                self._emit_log(f"错误：{e}\n{tb}")
                with self._lock:
                    self._error = str(e)
                    self._status = f"执行失败：{e}"
                    self._running = False

        threading.Thread(target=_worker, daemon=True).start()
        return {"ok": True}

    def _get_creds(self, params: dict) -> tuple:
        cfg = _load_cfg()
        acc = str(params.get("account") or cfg.get("account") or "").strip()
        pwd = str(params.get("password") or cfg.get("password") or "")
        unit = str(params.get("unit") or cfg.get("unit") or "外部单位").strip() or "外部单位"
        if not acc or not pwd:
            raise RuntimeError("请先点击右上角「账号设置」填写 e基建 2.0 账号和密码。")
        return acc, pwd, unit

    # ── 模块 1：日计划全自动审批 ─────────────────────────────────────────
    def start_daily_plan(self, params: dict) -> dict:
        def _run():
            acc, pwd, unit = self._get_creds(params)
            tbl = str(params.get("plan_table") or "").strip()
            if not tbl or not os.path.isfile(tbl):
                raise RuntimeError("请先选择《明日施工计划》参考表格（.xlsx 或 .csv）。")
            bl_raw = str(params.get("blacklist") or "")
            bl = [x.strip() for x in bl_raw.replace("，", ",").split(",") if x.strip()]
            _save_cfg({"daily_plan_table": tbl, "dp_blacklist": bl_raw})

            rule_cfg = RuleConfig(
                require_next_day_plan=bool(params.get("require_next_day", True)),
                require_not_overnight=bool(params.get("require_not_overnight", True)),
                check_planned_date=bool(params.get("check_date", True)),
                target_work_date=str(params.get("target_date") or "").strip(),
                check_leader=True,
                check_tower=bool(params.get("check_tower", True)),
                check_procedure=bool(params.get("check_procedure", True)),
                min_risk_level_auto=int(params.get("min_risk_level", 1) or 1),
                leader_blacklist=bl,
                check_split_cards=bool(params.get("check_split_cards", True)),
                block_incomplete_team=bool(params.get("block_incomplete", False)),
                optional_transport=bool(params.get("optional_transport", True)),
                fail_action=str(params.get("fail_action") or "skip"),
            )
            res = run_daily_plan_approval(
                plan_table_path=tbl,
                rule_cfg=rule_cfg,
                apply_date=str(params.get("apply_date") or time.strftime("%Y-%m-%d")).strip(),
                dry_run=bool(params.get("dry_run", True)),
                account=acc,
                password=pwd,
                unit=unit,
                on_progress=lambda _k, pct, msg: self._set_progress(pct, msg),
            )
            mi = res.get("missing_info") or {}
            mode_txt = "预演核对" if res["dry_run"] else "全自动接口审批"
            self._set_progress(
                100,
                f"{mode_txt}完成：系统 {mi.get('rawCardCount', 0)} 卡 → 真实 {mi.get('mergedPlanCount', 0)} 条 | 本次待审 {res['total']} 条(通过 {res['passed']} / 拦截 {res['failed']})",
            )
            return res

        return self._launch_bg("daily_plan", _run)

    # ── 模块 2：班组数据极速导出 ─────────────────────────────────────────
    def start_team_export(self, params: dict) -> dict:
        def _run():
            acc, pwd, unit = self._get_creds(params)
            out_dir = Path(str(params.get("out_dir") or sgcc_env.default_output_dir()))
            out_dir.mkdir(parents=True, exist_ok=True)
            conc = int(params.get("concurrency") or 10)
            _save_cfg({"out_dir": str(out_dir), "concurrency": conc})
            out_path = out_dir / f"班组人员名单_{time.strftime('%Y%m%d_%H%M%S')}.xlsx"
            raw_json = sgcc_env.data_dir() / "last_raw.json"

            self._set_progress(15, "正在后台静默登录 e基建 2.0…")
            with EjiJian(
                account=acc,
                password=pwd,
                unit=unit,
                headless=False,
                concurrency=conc,
                on_progress=self._make_progress_cb(20, 65, "正在并发拉取班组人员"),
            ) as ej:
                if not ej.ensure_login():
                    raise RuntimeError("登录失败，请检查账号密码或单位。")
                teams = ej.crawl(out_json=raw_json)

            self._set_progress(90, "正在生成班组人员 Excel 台账…")
            saved = export_excel(teams, out_path)
            total_members = sum(len(t.get("members") or []) for t in teams)
            self._set_progress(100, f"导出完成：共 {len(teams)} 个班组，{total_members} 名人员")
            return {
                "team_count": len(teams),
                "member_count": total_members,
                "xlsx_path": str(saved),
                "out_dir": str(out_dir),
            }

        return self._launch_bg("team_export", _run)

    # ── 模块 3：班组人员每日异动雷达 ──────────────────────────────────────
    def start_radar(self, params: dict) -> dict:
        def _run():
            acc, pwd, unit = self._get_creds(params)
            out_dir = str(params.get("out_dir") or (sgcc_env.default_output_dir() / "班组异动日报"))
            base_snap = str(params.get("base_snapshot") or "").strip() or None
            conc = int(params.get("concurrency") or 10)
            _save_cfg({"radar_out_dir": out_dir})

            res = run_radar.run_once(
                account=acc,
                password=pwd,
                unit=unit,
                out_dir=out_dir,
                base_snapshot=base_snap,
                concurrency=conc,
                on_progress=self._make_progress_cb(15, 75, "异动雷达扫描中"),
            )
            snaps = [
                {"path": str(p), "label": snapshot_store.snapshot_label(p)}
                for p in snapshot_store.list_snapshots()[:20]
            ]
            rep = res.get("report") or {}
            sm = rep.get("summary") or {}
            t_cnt = sm.get("newTeams", sm.get("new_teams", 0))
            m_cnt = sm.get("newMembers", sm.get("new_members", 0))
            self._set_progress(100, f"异动扫描完成：当前 {t_cnt} 个班组 / {m_cnt} 人")
            return {
                "brief": res.get("brief", ""),
                "html_path": res.get("html_path", ""),
                "xlsx_path": res.get("xlsx_path", ""),
                "summary": sm,
                "snapshots": snaps,
            }

        return self._launch_bg("radar", _run)

    # ── 模块 4：站班会照片抓取 & 填入日报 ─────────────────────────────────
    def start_zbh(self, params: dict) -> dict:
        def _run():
            acc, pwd, unit = self._get_creds(params)
            date_str = str(params.get("date") or time.strftime("%Y-%m-%d")).strip()
            out_dir = str(params.get("out_dir") or (sgcc_env.default_output_dir() / "站班会照片输出"))
            tpl = str(params.get("template") or "").strip()
            min_persons = max(2, int(params.get("min_persons") or 5))
            only_group = bool(params.get("only_group", True))
            save_all = bool(params.get("save_all", False))
            _save_cfg({"zbh_out_dir": out_dir, "zbh_template": tpl, "zbh_min_persons": min_persons})

            res = fetch_and_pick_zbh_photos(
                date_str=date_str,
                out_dir=out_dir,
                account=acc,
                password=pwd,
                unit=unit,
                min_persons=min_persons,
                save_all_candidates=save_all,
                on_progress=self._make_progress_cb(10, 75, "站班会照片抓取与AI挑图"),
            )
            docx_path = ""
            if tpl and os.path.isfile(tpl):
                self._set_progress(90, "正在自动填入 Word 日报模板…")
                out_docx = Path(out_dir) / f"{date_str.replace('-', '.')}输电工程当日进度统计_已自动填入站班会照片.docx"
                docx_path = str(fill_word_report(res["records"], Path(tpl), out_docx, only_group=only_group))

            st = res.get("stats") or {}
            z_total = st.get("total_meetings", st.get("total", 0))
            z_group = st.get("group_picked", st.get("group", 0))
            self._set_progress(
                100,
                f"站班会抓取完成：共 {z_total} 场，达标合照(≥{min_persons}人) {z_group} 张",
            )
            return {
                "stats": st,
                "min_persons": min_persons,
                "picked_dir": str(res.get("picked_dir", "")),
                "gallery_path": str(res.get("gallery_path", "")),
                "docx_path": docx_path,
            }

        return self._launch_bg("zbh", _run)

    # ── 模块 5：攀西2标日报原生生成（零外部弹窗）────────────────────────────
    def start_px_report(self, params: dict) -> dict:
        def _run():
            tpl = str(params.get("template") or "").strip()
            if not tpl or not os.path.isfile(tpl):
                raise RuntimeError("请先选择昨日/模板 Word 日报（.docx）。")
            plan_xlsx = str(params.get("plan_xlsx") or "").strip()
            station_xlsx = str(params.get("station_xlsx") or "").strip()
            date_str = str(params.get("date") or time.strftime("%Y-%m-%d")).strip()
            weather_str = str(params.get("weather") or "晴").strip()
            fetch_weather = bool(params.get("fetch_weather", True))
            update_date = bool(params.get("update_date", True))
            out_dir = Path(str(params.get("out_dir") or (sgcc_env.default_output_dir() / "攀西2标日报")))
            out_dir.mkdir(parents=True, exist_ok=True)

            _save_cfg({
                "px_tpl": tpl,
                "px_plan": plan_xlsx,
                "px_station": station_xlsx,
                "px_out_dir": str(out_dir),
                "px_weather": weather_str,
            })

            px_cfg = dict(PX_DEFAULT_CFG)
            plan_records = None
            station_records = None
            weather_images = None

            if plan_xlsx and os.path.isfile(plan_xlsx):
                self._set_progress(20, "正在解析明日施工计划表…")
                plan_records = parse_plan_excel(plan_xlsx)
                self._emit_log(f"已解析施工计划 {len(plan_records)} 条")

            if station_xlsx and os.path.isfile(station_xlsx):
                self._set_progress(40, "正在解析站班会表格与内嵌照片…")
                station_records, _detected_dt = parse_station_excel(station_xlsx, px_cfg)
                self._emit_log(f"已解析站班会记录 {len(station_records)} 条")

            if fetch_weather:
                self._set_progress(55, "正在后台抓取盐源县 & 西昌市天气预报截图…")
                weather_images = fetch_weather_screenshots(
                    progress_cb=lambda m: self._emit_log(m),
                )

            self._set_progress(82, "正在合成标准格式 Word 日报…")
            out_docx = out_dir / f"{date_str.replace('-', '.')}输电工程当日进度统计.docx"
            logs = build_daily_report(
                template_docx=tpl,
                out_docx=str(out_docx),
                cfg=px_cfg,
                update_date=update_date,
                date_str=date_str,
                weather_str=weather_str,
                plan_records=plan_records,
                weather_images=weather_images,
                station_records=station_records,
            )
            for line in logs:
                self._emit_log(line)
            self._set_progress(100, f"攀西2标日报生成完成：{out_docx.name}")
            return {
                "docx_path": str(out_docx),
                "out_dir": str(out_dir),
                "logs": logs,
            }

        return self._launch_bg("px_report", _run)

    # ── 模块 6：日报系统纯接口审批（手动选标段 + 自动填审核人 + 模板核对）──────
    def rs_fetch_captcha(self, base_url: str = "") -> dict:
        try:
            url = str(base_url or _load_cfg().get("rs_url") or RS_DEFAULT_URL).strip()
            self._rs_client = ReportSysClient(base_url=url, token=self._rs_client.token)
            cap = self._rs_client.fetch_captcha()
            return {"ok": True, **cap}
        except Exception as e:
            return {"ok": False, "msg": str(e)}

    def rs_check_session(self) -> dict:
        try:
            if not self._rs_client.token:
                return {"ok": False, "logged_in": False}
            info = self._rs_client.get_info()
            sections = self._rs_client.list_sections()
            return {"ok": True, "logged_in": True, "user": info, "sections": sections}
        except Exception:
            self._rs_client.token = ""
            return {"ok": False, "logged_in": False}

    def rs_login(self, params: dict) -> dict:
        try:
            url = str(params.get("url") or RS_DEFAULT_URL).strip()
            acc = str(params.get("account") or "").strip()
            pwd = str(params.get("password") or "")
            code = str(params.get("code") or "").strip()
            uuid = str(params.get("uuid") or "").strip()
            if not acc or not pwd:
                return {"ok": False, "msg": "请填写日报系统账号和密码。"}
            self._rs_client = ReportSysClient(base_url=url)
            res = self._rs_client.login(acc, pwd, code=code, uuid=uuid)
            sections = self._rs_client.list_sections()
            _save_cfg({
                "rs_url": url,
                "rs_account": acc,
                "rs_password": pwd,
                "rs_token": res["token"],
            })
            return {"ok": True, "user": res["user"], "sections": sections}
        except Exception as e:
            return {"ok": False, "msg": str(e)}

    def rs_list_sections(self) -> dict:
        try:
            sections = self._rs_client.list_sections()
            return {"ok": True, "sections": sections}
        except Exception as e:
            return {"ok": False, "msg": str(e)}

    def rs_export_template(self) -> dict:
        try:
            out_dir = sgcc_env.default_output_dir()
            out_path = out_dir / "日报系统审核核对模板.xlsx"
            saved = generate_verify_template(out_path)
            try:
                os.startfile(str(saved))
            except Exception:
                pass
            return {"ok": True, "path": str(saved)}
        except Exception as e:
            return {"ok": False, "msg": str(e)}

    def start_report_sys(self, params: dict) -> dict:
        def _run():
            if not self._rs_client.token:
                raise RuntimeError("请先在上方输入图形验证码登录日报系统。")
            tbl = str(params.get("table_path") or "").strip()
            if not tbl or not os.path.isfile(tbl):
                raise RuntimeError("请先导入核对表格（可点击「下载核对模板」生成标准模板）。")
            section_id = str(params.get("section_id") or "").strip()
            job_date = str(params.get("job_date") or "").strip()
            approver = str(params.get("approver") or "").strip()
            dry_run = bool(params.get("dry_run", True))
            audit_reviewed = bool(params.get("audit_reviewed", False))
            link_ejijian = bool(params.get("link_ejijian", True))
            if not audit_reviewed and not dry_run and not approver:
                raise RuntimeError("执行真实审批前，请先填写「审核人姓名」。")

            _save_cfg({
                "rs_table": tbl,
                "rs_section_id": section_id,
                "rs_approver": approver,
                "rs_link_ejijian": link_ejijian,
            })

            ejijian_data = None
            if link_ejijian:
                acc, pwd, unit = self._get_creds({})
                ejijian_data = fetch_ejijian_daily_tickets(
                    job_date=job_date,
                    account=acc,
                    password=pwd,
                    unit=unit,
                    on_progress=self._make_progress_cb(8, 18, "正在联动 e基建 2.0 拉取权威作业票号"),
                )
                self._emit_log(
                    f"已联动 e基建 2.0（作业日 {ejijian_data.get('job_date', '')}）：获取权威作业票号 {len(ejijian_data.get('tickets') or [])} 个"
                )

            rule_cfg = ReportRuleConfig(
                check_leader=bool(params.get("check_leader", True)),
                check_ticket=bool(params.get("check_ticket", True)),
                check_risk=bool(params.get("check_risk", True)),
                check_point=bool(params.get("check_point", True)),
                check_plan=bool(params.get("check_plan", True)),
                link_ejijian=link_ejijian,
                fail_action=str(params.get("fail_action") or "skip"),
            )
            res = run_report_sys_approval(
                client=self._rs_client,
                table_path=tbl,
                rule_cfg=rule_cfg,
                section_id=section_id,
                job_date=job_date,
                approve_user=approver,
                dry_run=dry_run,
                audit_reviewed=audit_reviewed,
                ejijian_data=ejijian_data,
                out_dir=sgcc_env.default_output_dir() / "日报系统审批台账",
                on_progress=self._make_progress_cb(28 if link_ejijian else 10, 68 if link_ejijian else 85, "日报系统已审批复核中" if audit_reviewed else "日报系统接口核对中"),
            )
            if audit_reviewed:
                self._set_progress(
                    100,
                    f"日报系统已审批复核完成：共复核 {res['total']} 条（复核正常 {res['passed']} / 复核异常 {res['failed']}）",
                )
            else:
                mode_txt = "预演核对" if dry_run else "接口审批"
                self._set_progress(
                    100,
                    f"日报系统{mode_txt}完成：待审 {res['total']} 条（符合 {res['passed']} / 不符 {res['failed']}）",
                )
            return res

        return self._launch_bg("report_sys", _run)

    # ── 模块 7：易建通（人员一致核查 + 实时打卡与日报核查，独立隔开 VPN）────────
    def yjt_check_session(self) -> dict:
        return yjt_core.yjt_check_session()

    def yjt_get_captcha(self, force_refresh: bool = True) -> dict:
        return yjt_core.yjt_get_captcha(force_refresh=bool(force_refresh))

    def yjt_login(self, params: dict) -> dict:
        acc = str(params.get("account") or "").strip()
        pwd = str(params.get("password") or "")
        code = str(params.get("captcha") or "").strip()
        if not acc or not pwd:
            return {"ok": False, "msg": "请填写易建通账号和密码。"}
        if not code:
            return {"ok": False, "msg": "请先输入图形验证码。"}
        res = yjt_core.yjt_submit_login(acc, pwd, code)
        if res.get("ok"):
            _save_cfg({"yjt_account": acc, "yjt_password": pwd})
        return res

    def start_yjt_person_compare(self, params: dict) -> dict:
        def _run():
            only_sub = bool(params.get("only_subcontractor", True))
            only_entered = bool(params.get("only_entered", True))
            refresh_ej = bool(params.get("refresh_ejijian", False))
            strict_other = bool(params.get("strict_other_post", False))

            yjt_persons = yjt_core.fetch_yjt_all_persons(
                on_progress=self._make_progress_cb(5, 35, "正在拉取易建通人员台账")
            )
            self._emit_log(f"易建通全量人员台账已拉取：{len(yjt_persons)} 人")

            raw_json = sgcc_env.data_dir() / "last_raw.json"
            ej_teams = None
            if (not refresh_ej) and raw_json.exists():
                try:
                    ej_teams = json.loads(raw_json.read_text(encoding="utf-8-sig"))
                    self._set_progress(65, f"已复用 e基建 2.0 班组快照（{len(ej_teams)} 个班组）…")
                except Exception:
                    ej_teams = None

            if not ej_teams:
                acc, pwd, unit = self._get_creds({})
                self._set_progress(45, "正在从 e基建 2.0 实时拉取全部班组与人员…")
                with EjiJian(
                    account=acc,
                    password=pwd,
                    unit=unit,
                    headless=False,
                    concurrency=10,
                    on_progress=self._make_progress_cb(48, 35, "拉取 e基建班组人员"),
                ) as ej:
                    if not ej.ensure_login():
                        raise RuntimeError("e基建 2.0 登录失败，请先在右上角「账号设置」确认账号密码。")
                    ej_teams = ej.crawl(out_json=raw_json)

            self._set_progress(86, "正在对比分包单位、岗位与单边缺失情况…")
            res = yjt_core.compare_yjt_vs_ejijian(
                yjt_persons=yjt_persons,
                ej_teams=ej_teams,
                only_subcontractor=only_sub,
                only_entered=only_entered,
                strict_other_post=strict_other,
            )
            sm = res["summary"]
            self._set_progress(
                100,
                f"人员对比完成：匹配 {sm['matched']} 人（一致 {sm['consistent']} / 单位不符 {sm['unit_diff']+sm['both_diff']} / 岗位不符 {sm['post_diff']+sm['both_diff']}），单边缺失 {sm['only_yjt']+sm['only_ej']} 人",
            )
            return res

        return self._launch_bg("yjt_person", _run)

    def start_yjt_punch_audit(self, params: dict) -> dict:
        def _run():
            if not self._rs_client.token:
                raise RuntimeError("请先点击右上角「多平台账号中心」登录日报系统，才能同步拉取日报计划人员名单。")

            dt = str(params.get("date") or time.strftime("%Y-%m-%d")).strip()
            section_id = str(params.get("section_id") or "").strip()
            include_pending = bool(params.get("include_pending", True))
            only_sub = bool(params.get("only_subcontractor", True))

            self._set_progress(8, f"正在拉取日报计划系统 {dt} 计划人员…")
            dp_data = fetch_daily_plan_people(
                client=self._rs_client,
                section_id=section_id,
                job_date=dt,
                include_pending=include_pending,
                on_progress=self._make_progress_cb(10, 22, "提取日报计划人员"),
            )
            self._emit_log(f"日报系统 {dt}：共 {dp_data['report_count']} 条日报，涉及 {dp_data['person_count']} 名计划人员")

            yjt_persons = yjt_core.fetch_yjt_all_persons(
                on_progress=self._make_progress_cb(34, 20, "拉取易建通在册分包人员")
            )
            punches, leaves = yjt_core.fetch_yjt_punch_and_leaves(
                date_str=dt,
                on_progress=self._make_progress_cb(56, 26, f"拉取易建通 {dt} 实时打卡与请假记录"),
            )

            self._set_progress(86, "正在按黄/绿/蓝规则交叉核对打卡与日报计划…")
            res = yjt_core.compare_punch_vs_daily_plan(
                yjt_persons=yjt_persons,
                punch_records=punches,
                leave_records=leaves,
                daily_plan_data=dp_data,
                date_str=dt,
                only_subcontractor=only_sub,
            )
            sm = res["summary"]
            self._set_progress(
                100,
                f"实时打卡核查完成：共 {sm['total']} 人 | 计划作业点(黄){sm['yellow_ok']} | 非计划休息(绿){sm['green_ok']} | 无信号补卡(蓝){sm['blue_nosignal']} | 异常(红){sm['red_anomaly']}",
            )
            return res

        return self._launch_bg("yjt_punch", _run)


def main():
    if "--selftest" in sys.argv:
        import webview  # noqa: F401
        sys.exit(0)

    import webview

    ui_html = APP_ROOT / "ui" / "index.html"
    api = WorkbenchAPI()
    win = webview.create_window(
        title="e基建 2.0 · 工程智慧工作台",
        url=ui_html.as_uri(),
        js_api=api,
        width=1280,
        height=820,
        min_size=(1060, 680),
        background_color="#F4F5F7",
        text_select=True,
    )
    api.bind_window(win)
    webview.start(gui="edgechromium", debug=False)


if __name__ == "__main__":
    main()
