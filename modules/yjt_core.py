# -*- coding: utf-8 -*-
"""
易建通（现场作业人员实名制管控系统 V1.0）核心引擎
====================================================
网址：https://sgwpdm.sc.sgcc.com.cn:20443/dxzg/login

核心铁律：
  1. 站点启用瑞数 WAF，严禁使用 urllib/requests/curl 直接发包（会立刻封 IP）；
  2. 所有易建通访问 100% 在独立常驻真机 Chrome（端口 29335，profile: yjt-profile）内执行，
     强制传入 --no-proxy-server 并清除代理环境变量，完全隔开系统 VPN/代理；
  3. 图形验证码（及可选微信扫码）直接在工作台 UI 展示，由用户本人输入后提交。

两大核查能力：
  1. 易建通人员 ↔ e基建 2.0 班组人员 一致性对比（分包单位 + 岗位 + 单边缺失）；
  2. 易建通实时打卡 ↔ 日报计划系统人员 一致性核查（严格黄/绿/蓝/红四色分类与预警）。
"""
import base64
import json
import os
import re
import subprocess
import sys
import threading
import time
import urllib.request
from pathlib import Path
from typing import Callable, Optional

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from playwright.sync_api import sync_playwright

import sgcc_browser
import sgcc_core
import sgcc_env
from plan_matcher import extract_towers

YJT_BASE = "https://YOUR_YJT_HOST"
YJT_LOGIN_URL = YJT_BASE + "/dxzg/login"
YJT_HOME_URL = YJT_BASE + "/dxzg/microWeb/dcpsitepunch/yzjlsgHome"
YJT_PERSON_URL = YJT_BASE + "/dxzg/microWeb/dcpsitepunch/personInfo"
YJT_RECORD_URL = YJT_BASE + "/dxzg/microWeb/dcpsitepunch/recordManage"
YJT_LEAVE_URL = YJT_BASE + "/dxzg/microWeb/dcpsitepunch/holidayManagement"
DEFAULT_YJT_PORT = 29335

_YJT_LOCK = threading.Lock()
_YJT_PROC = None
_YJT_PORT = None
_YJT_PROF = None


def _clean_text(s: str) -> str:
    return re.sub(r"[\s\u3000\u00a0]+", "", str(s or ""))


def _id_sig(s: str) -> str:
    """提取身份证号脱敏安全特征：前3位 + 后4位（兼容 511***********833X）。"""
    t = _clean_text(s).upper()
    if len(t) >= 15:
        return t[:3] + "|" + t[-4:]
    return ""


def _phone_sig(s: str) -> str:
    """提取手机号脱敏安全特征：前3位 + 后4位（兼容 138****4833）。"""
    t = re.sub(r"\D+", "", str(s or ""))
    # 若中间含 * 导致数字仅 7 位（如 1384833），也正好是前3+后4
    raw = _clean_text(s)
    if len(raw) == 11 and ("*" in raw or raw.isdigit()):
        return raw[:3] + "|" + raw[-4:]
    if len(t) == 7:
        return t[:3] + "|" + t[-4:]
    return ""


def _norm_unit(s: str) -> str:
    """标准化分包单位名称（去除 [专业分包] / [劳务分包] 等平台标签与空白）。"""
    t = _clean_text(s)
    t = re.sub(r"[\[［（(](?:专业分包|劳务分包|施工分包|分包|总包|监理|业主)[\]］）)]", "", t)
    t = re.sub(r"\[[^\]]*\]", "", t)
    return t


_KEY_POST_ALIAS = {
    "班组负责人": "班组负责人",
    "工作负责人": "班组负责人",
    "班长": "班组负责人",
    "副班长": "副班长",
    "班组安全员": "班组安全员",
    "安全员": "班组安全员",
    "班组技术员": "班组技术员",
    "技术员": "班组技术员",
    "班组质检员": "班组质检员",
    "质检员": "班组质检员",
    "质量员": "班组质检员",
}

_WORK_POST_ALIAS = {
    "起重作业人员": "吊车/起重作业",
    "吊车驾驶员": "吊车/起重作业",
    "汽车式起重机操作": "吊车/起重作业",
    "机械操作工": "机械/绞磨操作",
    "绞磨操作人员": "机械/绞磨操作",
    "绞磨操作": "机械/绞磨操作",
    "电工": "电工",
    "焊工": "焊工",
    "高空作业人员": "高空作业人员",
    "高空作业": "高空作业人员",
    "钢筋工": "钢筋工",
    "架子工": "架子工",
    "测量员": "测量员",
    "压接工": "压接工",
    "车辆驾驶员": "车辆驾驶员",
    "信息资料员": "信息资料员",
    "厨师": "厨师",
    "特种作业人员": "特种作业人员",
}

_GENERAL_POSTS = {"其他人员", "一般作业人员", "普工", "其他", "杂工", ""}


def _canon_posts(raw_post: str, strict_other: bool = False) -> set:
    parts = [p.strip() for p in re.split(r"[,，、;/\s]+", str(raw_post or "")) if p.strip()]
    if not parts:
        return {"通用作业人员"}
    out = set()
    for p in parts:
        if p in _KEY_POST_ALIAS:
            out.add(_KEY_POST_ALIAS[p])
        elif p in _WORK_POST_ALIAS:
            out.add(_WORK_POST_ALIAS[p])
        elif p in _GENERAL_POSTS:
            out.add("通用作业人员")
        else:
            out.add(p)
    return out


def _posts_match(yjt_post: str, ej_post: str, strict_other: bool = False) -> tuple:
    p1 = str(yjt_post or "").strip()
    p2 = str(ej_post or "").strip()
    c1 = _canon_posts(p1)
    c2 = _canon_posts(p2)
    if c1 == c2:
        return True, "一致"
    # 若存在工种重叠（例如 特种作业人员 与 具体电工/焊工），视关键岗是否冲突判断
    key1 = c1 & set(_KEY_POST_ALIAS.values())
    key2 = c2 & set(_KEY_POST_ALIAS.values())
    if key1 or key2:
        # 班长 vs 副班长 给严格提示；关键岗必须完全相同
        if key1 == key2 and (c1 & c2):
            return True, "一致"
        return False, f"岗位不符（易建通:{p1 or '空'} ≠ e基建:{p2 or '空'}）"
    # 非关键岗若工种有交集（如 "电工,焊工" vs "电工" 或 "特种作业人员"）
    if (c1 & c2) and "通用作业人员" not in (c1 ^ c2):
        return True, "工种一致"
    if ("特种作业人员" in c2) and (c1 & {"电工", "焊工", "吊车/起重作业", "机械/绞磨操作", "高空作业人员", "压接工", "架子工"}):
        return True, "特种工种一致"
    return False, f"岗位不符（易建通:{p1 or '空'} ≠ e基建:{p2 or '空'}）"


# ── 独立隔开 VPN 的常驻 Chrome 浏览器管理 ──────────────────────────────────

def _cdp_alive(port: int) -> bool:
    opener = urllib.request.build_opener(urllib.request.ProxyHandler({}))
    try:
        with opener.open(f"http://127.0.0.1:{port}/json/version", timeout=1.2) as r:
            return b"Browser" in r.read()
    except Exception:
        return False


def shutdown_yjt_browser():
    """退出工作台时优雅关闭易建通独立 Chrome 进程并清理崩溃状态。"""
    global _YJT_PROC, _YJT_PORT, _YJT_PROF
    proc = _YJT_PROC
    prof = _YJT_PROF
    _YJT_PROC = None
    _YJT_PORT = None
    if proc is not None:
        try:
            sgcc_core._graceful_close_windows(proc.pid)
            proc.wait(timeout=3)
        except Exception:
            try:
                proc.terminate()
                proc.wait(timeout=2)
            except Exception:
                try:
                    proc.kill()
                except Exception:
                    pass
    if prof:
        sgcc_core._clean_crash_state(prof)


def _ensure_yjt_chrome(silent: Optional[bool] = None, force_kind: str = "", force_exe: str = "", force_fresh: bool = False) -> int:
    """确保端口 29335 上的易建通独立真机 Chrome/Edge 处于运行就绪状态（完全隔开 VPN/代理）。"""
    global _YJT_PROC, _YJT_PORT, _YJT_PROF
    use_silent = sgcc_core.DEFAULT_SILENT if silent is None else bool(silent)

    if force_fresh:
        shutdown_yjt_browser()

    if not force_fresh and _YJT_PORT and _cdp_alive(_YJT_PORT):
        if use_silent and _YJT_PROC:
            sgcc_core._hide_windows_for_pid(_YJT_PROC.pid)
        return _YJT_PORT

    # 若外部/调试已启动在 DEFAULT_YJT_PORT 上，直接复用
    if not force_fresh and _cdp_alive(DEFAULT_YJT_PORT):
        _YJT_PORT = DEFAULT_YJT_PORT
        return DEFAULT_YJT_PORT

    if force_exe:
        kind = force_kind or ("edge" if "edge" in force_exe.lower() else "chrome")
        exe = force_exe
    else:
        kind, exe = sgcc_browser.pick_browser("auto", "")

    prof_name = "yjt-profile" if kind == "chrome" else f"yjt-profile-{kind}"
    prof = sgcc_env.data_dir() / prof_name
    prof.mkdir(parents=True, exist_ok=True)
    sgcc_core._kill_orphans(prof)
    sgcc_core._clean_crash_state(prof)

    port = sgcc_core._free_port(DEFAULT_YJT_PORT)
    args = [
        exe,
        f"--remote-debugging-port={port}",
        f"--user-data-dir={prof}",
        "--remote-allow-origins=*",
        "--no-first-run",
        "--no-default-browser-check",
        "--hide-crash-restore-bubble",
        "--disable-session-crashed-bubble",
        "--noerrdialogs",
        "--disable-infobars",
        "--disable-blink-features=AutomationControlled",
        "--disable-background-timer-throttling",
        "--disable-renderer-backgrounding",
        "--no-proxy-server",
        "--ignore-certificate-errors",
        "--disable-gpu-sandbox",
    ]
    if use_silent:
        args.extend(["--window-position=-32000,-32000", "--window-size=1440,900"])
    else:
        args.extend(["--window-position=100,60", "--window-size=1320,840"])
    args.append("about:blank")

    clean_env = {k: v for k, v in os.environ.items() if "proxy" not in k.lower()}
    creationflags = getattr(subprocess, "CREATE_NO_WINDOW", 0) if sys.platform == "win32" else 0

    proc = subprocess.Popen(
        args,
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
        env=clean_env,
        creationflags=creationflags,
    )
    for _ in range(50):
        if use_silent:
            sgcc_core._hide_windows_for_pid(proc.pid)
        if proc.poll() is not None:
            raise RuntimeError(f"易建通独立浏览器启动失败（退出码 {proc.returncode}）：{exe}")
        if _cdp_alive(port):
            if use_silent:
                sgcc_core._hide_windows_for_pid(proc.pid)
            _YJT_PROC = proc
            _YJT_PORT = port
            _YJT_PROF = prof
            return port
        time.sleep(0.3)

    try:
        proc.terminate()
    except Exception:
        pass
    raise RuntimeError(f"易建通独立浏览器调试端口未响应（超时）：{exe}")


def _with_yjt_page(fn):
    """线程安全地连接易建通独立浏览器并执行页面操作；若首选浏览器 CDP 兼容异常则自动切换备选浏览器。"""
    with _YJT_LOCK:
        cands = sgcc_browser.list_candidate_browsers("auto", "")
        trials = [("", "", False)] + [(k, p, True) for (k, p, _) in cands]
        last_err = None
        for idx, (ckind, cexe, force_fresh) in enumerate(trials):
            pw = None
            br = None
            try:
                port = _ensure_yjt_chrome(force_kind=ckind, force_exe=cexe, force_fresh=force_fresh)
                pw = sync_playwright().start()
                br = pw.chromium.connect_over_cdp(f"http://127.0.0.1:{port}")
                ctx = br.contexts[0] if br.contexts else br.new_context()
                alive = [p for p in ctx.pages if not p.is_closed()]
                page = next((p for p in alive if "sgwpdm" in (p.url or "")), None) or (alive[0] if alive else ctx.new_page())
            except Exception as e:
                last_err = e
                try:
                    if br:
                        br.close()
                except Exception:
                    pass
                try:
                    if pw:
                        pw.stop()
                except Exception:
                    pass
                shutdown_yjt_browser()
                if idx + 1 < len(trials):
                    time.sleep(0.35)
                    continue
                err_str = str(last_err)
                if "setDownloadBehavior" in err_str or "Protocol error" in err_str:
                    raise RuntimeError(
                        f"当前电脑的 Chrome/Edge 版本过旧或不支持自动化调试协议（{err_str}）。"
                        "请将 Chrome 或 Microsoft Edge 升级至最新版本后重试。"
                    ) from last_err
                raise
            try:
                return fn(page)
            finally:
                try:
                    if br:
                        br.close()
                except Exception:
                    pass
                try:
                    if pw:
                        pw.stop()
                except Exception:
                    pass


def _safe_goto(page, url: str, timeout: int = 30000):
    """兼容慢网速与重定向的页面跳转（避免 networkidle 永久挂起超时）。"""
    try:
        page.goto(url, wait_until="domcontentloaded", timeout=timeout)
    except Exception as e:
        if "err_aborted" in str(e).lower():
            page.wait_for_timeout(1200)
            return
        page.goto(url, wait_until="load", timeout=timeout)


def _dismiss_reminders(page):
    try:
        page.evaluate(
            """() => {
                document.querySelectorAll(".kind-reminder .el-dialog__headerbtn, .kind-reminder button").forEach(b => {
                    try { b.click(); } catch (e) {}
                });
                document.querySelectorAll(".kind-reminder, .v-modal").forEach(el => { el.style.display = "none"; });
            }"""
        )
    except Exception:
        pass


def _check_page_logged_in(page) -> tuple:
    url = page.url or ""
    if "sgwpdm.sc.sgcc.com.cn" in url and "/login" not in url:
        user_name = page.evaluate(
            """() => {
                try {
                    const txt = document.body ? document.body.innerText : "";
                    const el = document.querySelector(".nsc-header-user, .user-name, .ant-dropdown-trigger");
                    return (el && el.innerText.trim()) || (txt.includes("人员总数") ? "已登录" : "");
                } catch (e) { return ""; }
            }"""
        ) or "已登录"
        return True, user_name[:30]
    return False, ""


def yjt_check_session() -> dict:
    """检查易建通是否已处于登录状态（若已启动或 profile 中保留有会话）。"""
    try:
        def _run(page):
            ok, label = _check_page_logged_in(page)
            if ok:
                return {"ok": True, "logged_in": True, "user_label": label}
            # 若当前是空白页，尝试直接打开首页验证免登 Cookie 是否仍有效
            if "sgwpdm" not in (page.url or ""):
                try:
                    _safe_goto(page, YJT_HOME_URL, timeout=20000)
                    page.wait_for_timeout(1200)
                    ok2, label2 = _check_page_logged_in(page)
                    if ok2:
                        _dismiss_reminders(page)
                        return {"ok": True, "logged_in": True, "user_label": label2}
                except Exception:
                    pass
            return {"ok": True, "logged_in": False, "user_label": ""}
        return _with_yjt_page(_run)
    except Exception as e:
        return {"ok": False, "logged_in": False, "msg": str(e)}


def _read_yjt_captcha(page, click_refresh: bool = False) -> str:
    """轮询等待易建通登录页验证码 Base64 图片加载完成，避免慢网速下读到空图。"""
    return page.evaluate(
        """async (doClick) => {
            const findCap = () => [...document.querySelectorAll("img")].find(i => {
                const s = i.src || "";
                return s.startsWith("data:image/") && s.length > 60;
            });
            let oldSrc = "";
            if (doClick) {
                const c = findCap();
                if (c) {
                    oldSrc = c.src || "";
                    c.click();
                }
            }
            const deadline = Date.now() + 8000;
            while (Date.now() < deadline) {
                const cur = findCap();
                if (cur && cur.src) {
                    if (!doClick || !oldSrc || cur.src !== oldSrc) {
                        return cur.src;
                    }
                }
                await new Promise(r => setTimeout(r, 250));
            }
            const fallback = findCap();
            return fallback ? fallback.src : "";
        }""",
        click_refresh,
    )


def yjt_get_captcha(force_refresh: bool = True) -> dict:
    """打开易建通登录页并返回最新图形验证码（Base64 DataURL），全程隔开 VPN。"""
    def _run(page):
        ok, label = _check_page_logged_in(page)
        if ok and not force_refresh:
            return {"ok": True, "logged_in": True, "user_label": label}
        if force_refresh:
            try:
                page.context.clear_cookies()
                page.evaluate("() => { try { localStorage.clear(); sessionStorage.clear(); } catch (e) {} }")
            except Exception:
                pass
        _safe_goto(page, YJT_LOGIN_URL, timeout=30000)
        page.wait_for_timeout(800)
        ok2, label2 = _check_page_logged_in(page)
        if ok2:
            _dismiss_reminders(page)
            return {"ok": True, "logged_in": True, "user_label": label2}

        page.wait_for_selector("#basic_username", timeout=20000)
        cap_b64 = _read_yjt_captcha(page, click_refresh=force_refresh)
        if not cap_b64:
            return {"ok": False, "logged_in": False, "msg": "未能读取到易建通图形验证码，请点击刷新重试或检查网络连通性"}
        return {"ok": True, "logged_in": False, "captcha_img": cap_b64}

    try:
        return _with_yjt_page(_run)
    except Exception as e:
        return {"ok": False, "logged_in": False, "msg": f"易建通连接失败（请确认无需/已隔开VPN可访问该域名）：{e}"}


def yjt_submit_login(username: str, password: str, captcha_code: str) -> dict:
    """填入账号、密码与用户输入的验证码点击登录；兼容大小写输入，且空验证码不触发页面刷新。"""
    code = re.sub(r"\s+", "", str(captcha_code or "")).lower()
    if not code:
        return {"ok": False, "logged_in": False, "msg": "请先输入图形验证码"}

    def _run(page):
        if "/login" not in (page.url or ""):
            ok, label = _check_page_logged_in(page)
            if ok:
                return {"ok": True, "logged_in": True, "user_label": label}
            page.goto(YJT_LOGIN_URL, wait_until="domcontentloaded", timeout=30000)

        page.wait_for_selector("#basic_username", timeout=20000)
        page.fill("#basic_username", str(username or "").strip())
        page.fill("#basic_password", str(password or ""))
        page.fill("#basic_captcha", code)
        btn = page.locator("button[type='submit'], button.ant-btn-primary, button:has-text('登录')").first
        if btn.count() > 0:
            btn.click()
        else:
            page.locator("button").first.click()

        for _ in range(25):
            if "/login" not in (page.url or ""):
                break
            txt = page.evaluate("() => document.body ? document.body.innerText : ''") or ""
            if "微信扫一扫" in txt:
                break
            err_txt = page.evaluate(
                """() => {
                    const el = document.querySelector(".ant-message-error, .el-message--error");
                    return el ? el.innerText.trim() : "";
                }"""
            )
            if err_txt:
                cap = _read_yjt_captcha(page, click_refresh=True)
                return {"ok": False, "logged_in": False, "msg": err_txt, "captcha_img": cap}
            page.wait_for_timeout(450)

        page.wait_for_timeout(1500)
        ok, label = _check_page_logged_in(page)
        if ok:
            _dismiss_reminders(page)
            return {"ok": True, "logged_in": True, "user_label": label}

        # 检查是否弹出微信扫码人脸识别
        body_txt = page.evaluate("() => document.body ? document.body.innerText : ''") or ""
        if "微信扫一扫" in body_txt:
            modal = page.locator(".ant-modal-content, .el-dialog").first
            raw = modal.screenshot() if (modal.count() > 0 and modal.is_visible()) else page.screenshot()
            b64 = "data:image/png;base64," + base64.b64encode(raw).decode("ascii")
            return {"ok": False, "need_qr": True, "qr_img": b64, "msg": "该账号需要微信扫码人脸识别"}

        cap = _read_yjt_captcha(page, click_refresh=True)
        return {"ok": False, "logged_in": False, "msg": "登录未成功，请核对账号、密码与验证码后重试", "captcha_img": cap}

    try:
        return _with_yjt_page(_run)
    except Exception as e:
        return {"ok": False, "logged_in": False, "msg": str(e)}


# ── 页面数据采集（全部通过 Vue 组件实例 + 内部加密通道，零直连封 IP 风险）────

def fetch_yjt_all_persons(on_progress: Optional[Callable] = None) -> list:
    """拉取易建通「现场作业人员」全量人员台账（自动清空残留筛选 + 稳健分页去重）。"""
    on_progress = on_progress or (lambda *a, **k: None)
    on_progress("status", 15, "正在从易建通拉取全部人员台账…")

    def _run(page):
        ok, _ = _check_page_logged_in(page)
        if not ok:
            raise PermissionError("易建通尚未登录或会话已过期，请先输入验证码登录易建通。")
        _safe_goto(page, YJT_PERSON_URL, timeout=30000)
        page.wait_for_timeout(1500)
        _dismiss_reminders(page)

        data = page.evaluate(
            """async () => {
                let vm = null;
                for (let t = 0; t < 20; t++) {
                    for (const el of document.querySelectorAll("*")) {
                        const v = el.__vue__;
                        if (v && v.$options && v.$options.name === "personInfo") { vm = v; break; }
                    }
                    if (vm) break;
                    await new Promise(r => setTimeout(r, 300));
                }
                if (!vm) return { ok: false, msg: "未找到 personInfo 页面组件" };

                const isBusy = () => !!(vm.tableLoading || vm.loading);
                const sigOf = (rows) => (rows || []).slice(0, 5).map(r => r.id || r.personName || "").join(",") + "#" + (rows || []).length;
                const waitIdle = async (prevSig, expectMin) => {
                    await new Promise(r => setTimeout(r, 450));
                    for (let i = 0; i < 48; i++) {
                        const curSig = sigOf(vm.tableData);
                        const curLen = (vm.tableData || []).length;
                        if (!isBusy() && (curSig !== prevSig || (expectMin && curLen >= expectMin))) {
                            break;
                        }
                        await new Promise(r => setTimeout(r, 250));
                    }
                    await new Promise(r => setTimeout(r, 200));
                };

                // 清空可能残留的姓名/身份证/手机号筛选条件
                if (vm.queryForm) {
                    for (const k of ["personName", "identityCardNumber", "phoneNumber", "name"]) {
                        if (k in vm.queryForm) vm.queryForm[k] = "";
                    }
                }

                const sig0 = sigOf(vm.tableData);
                vm.queryForm.pageSize = 100;
                vm.queryForm.current = 1;
                if (typeof vm.handleSizeChange === "function") vm.handleSizeChange(100);
                else if (typeof vm.handleQuery === "function") vm.handleQuery();
                else if (typeof vm.getList === "function") vm.getList();
                await waitIdle(sig0, Math.min(100, Number(vm.total || 0)));

                const all = [];
                const seen = new Set();
                const pushRows = (rows) => {
                    let added = 0;
                    for (const r of (rows || [])) {
                        const k = r.id || (r.personName + "|" + r.identityCardNumber);
                        if (!seen.has(k)) { seen.add(k); all.push(r); added++; }
                    }
                    return added;
                };
                pushRows(vm.tableData);

                const total = Number(vm.total || all.length);
                const pageLen = (vm.tableData || []).length || 100;
                if (all.length < total && pageLen > 0) {
                    const maxPages = Math.min(60, Math.ceil(total / pageLen) + 2);
                    let emptyStreak = 0;
                    for (let p = 2; p <= maxPages; p++) {
                        if (all.length >= total) break;
                        const prevSig = sigOf(vm.tableData);
                        let added = 0;
                        for (let retry = 0; retry < 3; retry++) {
                            if (vm.queryForm) vm.queryForm.current = p;
                            if (typeof vm.handleCurrentChange === "function") vm.handleCurrentChange(p);
                            else if (typeof vm.getList === "function") vm.getList();
                            await waitIdle(prevSig, 0);
                            added = pushRows(vm.tableData);
                            if (added > 0) break;
                            await new Promise(r => setTimeout(r, 800));
                        }
                        if (added === 0) {
                            emptyStreak++;
                            if (emptyStreak >= 2) break;
                        } else {
                            emptyStreak = 0;
                        }
                    }
                }
                return { ok: true, total, rows: all };
            }"""
        )
        if not data.get("ok"):
            raise RuntimeError(data.get("msg") or "拉取易建通人员台账失败")
        return data

    data = _with_yjt_page(_run)
    rows = data["rows"]
    total = int(data.get("total") or len(rows))
    if total > len(rows):
        on_progress("status", 45, f"已拉取易建通人员台账 {len(rows)}/{total} 人（缺失人员将在对比时按姓名自动定向复查）")
    else:
        on_progress("status", 45, f"已拉取易建通人员台账 {len(rows)} 人")
    return rows


def fetch_yjt_persons_by_names(names: list, on_progress: Optional[Callable] = None) -> list:
    """
    针对全量分页未命中的人员姓名，直接在易建通「现场作业人员」页面按姓名精准定向复查，
    彻底兜底平台分页上限（如 500 条截断）或翻页抖动导致的漏人问题。
    """
    uniq_names = list(dict.fromkeys(_clean_text(n) for n in (names or []) if _clean_text(n)))
    if not uniq_names:
        return []
    on_progress = on_progress or (lambda *a, **k: None)

    def _run(page):
        ok, _ = _check_page_logged_in(page)
        if not ok:
            return []
        if "personInfo" not in (page.url or ""):
            _safe_goto(page, YJT_PERSON_URL, timeout=30000)
            page.wait_for_timeout(1200)
            _dismiss_reminders(page)

        res = page.evaluate(
            """async (targetNames) => {
                let vm = null;
                for (let t = 0; t < 15; t++) {
                    for (const el of document.querySelectorAll("*")) {
                        const v = el.__vue__;
                        if (v && v.$options && v.$options.name === "personInfo") { vm = v; break; }
                    }
                    if (vm) break;
                    await new Promise(r => setTimeout(r, 300));
                }
                if (!vm || !vm.queryForm) return [];

                const isBusy = () => !!(vm.tableLoading || vm.loading);
                const sigOf = (rows) => (rows || []).slice(0, 5).map(r => (r.id || "") + ":" + (r.personName || "")).join(",") + "#" + (rows || []).length;
                const found = [];
                const seen = new Set();

                // 尽量清空其它筛选，避免残留条件影响姓名查询
                for (const k of ["identityCardNumber", "phoneNumber", "userType", "checkStatus"]) {
                    if (k in vm.queryForm) vm.queryForm[k] = "";
                }
                vm.queryForm.pageSize = 50;

                for (const nm of targetNames) {
                    const prevSig = sigOf(vm.tableData);
                    vm.queryForm.personName = nm;
                    vm.queryForm.current = 1;
                    if (typeof vm.handleQuery === "function") vm.handleQuery();
                    else if (typeof vm.getList === "function") vm.getList();
                    else if (typeof vm.handleCurrentChange === "function") vm.handleCurrentChange(1);

                    await new Promise(r => setTimeout(r, 220));
                    for (let i = 0; i < 18; i++) {
                        const rows = vm.tableData || [];
                        const hitExact = rows.some(r => String(r.personName || "").replace(/\\s+/g, "") === nm);
                        if (!isBusy() && (hitExact || sigOf(rows) !== prevSig || i >= 4)) {
                            break;
                        }
                        await new Promise(r => setTimeout(r, 200));
                    }
                    for (const r of (vm.tableData || [])) {
                        const rn = String(r.personName || "").replace(/\\s+/g, "");
                        if (rn === nm) {
                            const k = r.id || (rn + "|" + (r.identityCardNumber || ""));
                            if (!seen.has(k)) {
                                seen.add(k);
                                found.push(r);
                            }
                        }
                    }
                }
                vm.queryForm.personName = "";
                return found;
            }""",
            uniq_names,
        )
        return res if isinstance(res, list) else []

    try:
        return _with_yjt_page(_run)
    except Exception:
        return []


def fetch_yjt_punch_and_leaves(date_str: str, on_progress: Optional[Callable] = None) -> tuple:
    """一次浏览器会话内依次拉取易建通指定日期的全部打卡记录与有效请假人员。"""
    on_progress = on_progress or (lambda *a, **k: None)
    dt = str(date_str or "").strip() or time.strftime("%Y-%m-%d")
    on_progress("status", 50, f"正在拉取易建通 {dt} 实时打卡记录…")

    def _run(page):
        ok, _ = _check_page_logged_in(page)
        if not ok:
            raise PermissionError("易建通尚未登录或会话已过期，请先输入验证码登录易建通。")

        # 1. 拉取当日全量打卡记录
        _safe_goto(page, YJT_RECORD_URL, timeout=30000)
        page.wait_for_timeout(1500)
        _dismiss_reminders(page)

        punch_res = page.evaluate(
            """async (dt) => {
                let vm = null;
                for (let t = 0; t < 20; t++) {
                    for (const el of document.querySelectorAll("*")) {
                        const v = el.__vue__;
                        if (v && v.$data && "tableData" in v.$data && v.queryForm && "signDateStart" in v.queryForm) {
                            vm = v; break;
                        }
                    }
                    if (vm) break;
                    await new Promise(r => setTimeout(r, 300));
                }
                if (!vm) return { ok: false, msg: "未找到 recordManage 打卡记录组件" };

                const sigOf = (rows) => (rows || []).slice(0, 5).map(r => r.id || (r.personName + "|" + r.signTime)).join(",");
                const waitIdle = async (prevSig) => {
                    await new Promise(r => setTimeout(r, 600));
                    for (let i = 0; i < 48; i++) {
                        const curSig = sigOf(vm.tableData);
                        if (!vm.tableLoading && (i >= 4 || curSig !== prevSig)) break;
                        await new Promise(r => setTimeout(r, 250));
                    }
                    await new Promise(r => setTimeout(r, 250));
                };

                const sig0 = sigOf(vm.tableData);
                vm.queryForm.signDateStart = dt;
                vm.queryForm.signDateEnd = dt;
                vm.queryForm.time = [dt, dt];
                vm.queryForm.current = 1;
                vm.queryForm.pageSize = 1000;
                if (typeof vm.handleQuery === "function") vm.handleQuery();
                else if (typeof vm.handleSizeChange === "function") vm.handleSizeChange(1000);
                await waitIdle(sig0);

                const all = [];
                const seen = new Set();
                const pushRows = (rows) => {
                    let added = 0;
                    for (const r of (rows || [])) {
                        const k = r.id || (r.personName + "|" + r.signTime + "|" + r.signWordSiteName);
                        if (!seen.has(k)) { seen.add(k); all.push(r); added++; }
                    }
                    return added;
                };
                pushRows(vm.tableData);

                const total = Number(vm.total || all.length);
                const pageLen = (vm.tableData || []).length || 1000;
                if (all.length < total && pageLen > 0) {
                    const maxPages = Math.min(30, Math.ceil(total / pageLen) + 1);
                    for (let p = 2; p <= maxPages; p++) {
                        if (all.length >= total) break;
                        const prevSig = sigOf(vm.tableData);
                        vm.handleCurrentChange(p);
                        await waitIdle(prevSig);
                        if (!vm.tableData || !vm.tableData.length) break;
                        const added = pushRows(vm.tableData);
                        if (added === 0 && sigOf(vm.tableData) === prevSig) {
                            await new Promise(r => setTimeout(r, 600));
                            vm.handleCurrentChange(p);
                            await waitIdle(prevSig);
                            pushRows(vm.tableData);
                        }
                    }
                }
                return { ok: true, total, rows: all };
            }""",
            dt,
        )
        if not punch_res.get("ok"):
            raise RuntimeError(punch_res.get("msg") or "拉取易建通打卡记录失败")

        # 2. 拉取请假人员清单（防止把已请假人员误判为未打卡异常）
        leaves = []
        try:
            _safe_goto(page, YJT_LEAVE_URL, timeout=25000)
            page.wait_for_timeout(1200)
            _dismiss_reminders(page)
            lv_res = page.evaluate(
                """async (dt) => {
                    let vm = null;
                    for (let t = 0; t < 15; t++) {
                        for (const el of document.querySelectorAll("*")) {
                            const v = el.__vue__;
                            if (v && v.$options && v.$options.name === "holidayManagement") { vm = v; break; }
                        }
                        if (vm) break;
                        await new Promise(r => setTimeout(r, 300));
                    }
                    if (!vm) return [];
                    if (vm.queryForm) {
                        vm.queryForm.current = 1;
                        vm.queryForm.pageSize = 200;
                    }
                    if (typeof vm.handleSizeChange === "function") vm.handleSizeChange(200);
                    await new Promise(r => setTimeout(r, 600));
                    for (let i = 0; i < 30; i++) {
                        if (!vm.tableLoading) break;
                        await new Promise(r => setTimeout(r, 250));
                    }
                    await new Promise(r => setTimeout(r, 300));
                    const all = [...(vm.tableData || [])];
                    const total = Number(vm.total || all.length);
                    if (all.length < total && (vm.tableData || []).length > 0 && typeof vm.handleCurrentChange === "function") {
                        const maxP = Math.min(20, Math.ceil(total / vm.tableData.length) + 1);
                        for (let p = 2; p <= maxP; p++) {
                            if (all.length >= total) break;
                            vm.handleCurrentChange(p);
                            await new Promise(r => setTimeout(r, 500));
                            for (let i = 0; i < 24; i++) {
                                if (!vm.tableLoading) break;
                                await new Promise(r => setTimeout(r, 250));
                            }
                            if (!vm.tableData || !vm.tableData.length) break;
                            all.push(...vm.tableData);
                        }
                    }
                    return all.filter(r => {
                        const s = String(r.startDate || "").slice(0, 10);
                        const e = String(r.clearanceDate || s).slice(0, 10);
                        return s && s <= dt && dt <= e;
                    });
                }""",
                dt,
            )
            leaves = lv_res or []
        except Exception:
            leaves = []

        return punch_res["rows"], leaves

    punches, leaves = _with_yjt_page(_run)
    on_progress("status", 75, f"已拉取 {dt} 打卡 {len(punches)} 条 / 当日请假 {len(leaves)} 人")
    return punches, leaves


# ── 核心核查算法 1：易建通人员 ↔ e基建 2.0 人员一致性对比 ───────────────────

def compare_yjt_vs_ejijian(
    yjt_persons: list,
    ej_teams: list,
    only_subcontractor: bool = True,
    only_entered: bool = True,
    strict_other_post: bool = False,
    out_dir=None,
    recheck_missing_in_yjt: bool = True,
) -> dict:
    """对比易建通人员与 e基建 2.0 班组人员的分包单位和岗位是否一致，并导出多 Sheet Excel 台账。"""
    # 1. 展平 e基建 2.0 班组人员（一个人可能挂靠多个班组，保留全部班组去重）
    ej_list = []
    seen_ej = {}
    for t in (ej_teams or []):
        tname = str(t.get("workingTeamName") or "").strip()
        unit = str(t.get("subcontractUnitName") or "").strip()
        sec = str(t.get("biddingSectionName") or "").strip()
        for m in (t.get("members") or []):
            name = _clean_text(m.get("name") or "")
            if not name:
                continue
            idc = str(m.get("idCard") or "").strip()
            ph = str(m.get("phone") or "").strip()
            key = f"{name}|{_id_sig(idc) or _phone_sig(ph)}"
            if key in seen_ej:
                # 若同人挂靠多个班组，拼接班组名
                rec = seen_ej[key]
                if tname and tname not in rec["teams"]:
                    rec["teams"].append(tname)
                if m.get("post") and m["post"] not in rec["posts"]:
                    rec["posts"].append(str(m["post"]).strip())
                continue
            rec = {
                "name": name,
                "unit": unit,
                "post": str(m.get("post") or "").strip(),
                "posts": [str(m.get("post") or "").strip()] if m.get("post") else [],
                "teams": [tname] if tname else [],
                "idCard": idc,
                "phone": ph,
                "idSig": _id_sig(idc),
                "phSig": _phone_sig(ph),
                "section": sec,
            }
            seen_ej[key] = rec
            ej_list.append(rec)

    def _run_match(raw_yjt_rows: list):
        yjt_list_local = []
        non_entered_by_name = {}
        for r in (raw_yjt_rows or []):
            name = _clean_text(r.get("personName") or "")
            if not name:
                continue
            utype = str(r.get("userTypeName") or "").strip()
            cst = str(r.get("checkStatusName") or "").strip()
            if only_subcontractor and utype != "分包":
                non_entered_by_name.setdefault(name, f"人员类型为「{utype or '非分包'}」")
                continue
            if only_entered and cst and cst != "已入场":
                non_entered_by_name.setdefault(name, f"状态为「{cst}」（非已入场）")
                continue
            yjt_list_local.append({
                "name": name,
                "unit": str(r.get("unitName") or "").strip(),
                "post": str(r.get("postName") or "").strip(),
                "keyPost": str(r.get("keyTechnicalPostName") or "").strip(),
                "idCard": str(r.get("identityCardNumber") or "").strip(),
                "phone": str(r.get("phoneNumber") or "").strip(),
                "idSig": _id_sig(r.get("identityCardNumber") or ""),
                "phSig": _phone_sig(r.get("phoneNumber") or ""),
                "section": str(r.get("sectionName") or "").strip(),
                "userType": utype,
                "checkStatus": cst,
                "accessState": str(r.get("accessStateName") or "").strip(),
            })

        used_ej_local = set()
        matched_local = []
        only_yjt_local = []

        def _find_ej_idx(yp):
            if yp["idSig"]:
                for i, ep in enumerate(ej_list):
                    if i not in used_ej_local and ep["name"] == yp["name"] and ep["idSig"] == yp["idSig"]:
                        return i
            if yp["phSig"]:
                for i, ep in enumerate(ej_list):
                    if i not in used_ej_local and ep["name"] == yp["name"] and ep["phSig"] == yp["phSig"]:
                        return i
            for i, ep in enumerate(ej_list):
                if i not in used_ej_local and ep["name"] == yp["name"]:
                    return i
            return None

        for yp in yjt_list_local:
            idx = _find_ej_idx(yp)
            if idx is None:
                only_yjt_local.append(yp)
            else:
                used_ej_local.add(idx)
                matched_local.append((yp, ej_list[idx]))

        only_ej_local = [ep for i, ep in enumerate(ej_list) if i not in used_ej_local]
        return yjt_list_local, matched_local, only_yjt_local, only_ej_local, non_entered_by_name

    # 2. 第一轮全量匹配
    merged_yjt_raw = list(yjt_persons or [])
    yjt_list, matched_pairs, only_yjt, only_ej, non_entered_map = _run_match(merged_yjt_raw)

    # 3. 漏人定向复查兜底：对「仅e基建存在」人员按姓名在易建通精准复查（防止分页截断漏人）
    if recheck_missing_in_yjt and only_ej and (_YJT_PROC is not None):
        missing_names = list(dict.fromkeys(ep["name"] for ep in only_ej if ep.get("name")))[:150]
        if missing_names:
            extra_rows = fetch_yjt_persons_by_names(missing_names)
            if extra_rows:
                seen_keys = {
                    (r.get("id") or f"{_clean_text(r.get('personName') or '')}|{r.get('identityCardNumber') or ''}")
                    for r in merged_yjt_raw
                }
                added_cnt = 0
                for er in extra_rows:
                    ek = er.get("id") or f"{_clean_text(er.get('personName') or '')}|{er.get('identityCardNumber') or ''}"
                    if ek not in seen_keys:
                        seen_keys.add(ek)
                        merged_yjt_raw.append(er)
                        added_cnt += 1
                if added_cnt > 0:
                    yjt_list, matched_pairs, only_yjt, only_ej, non_entered_map = _run_match(merged_yjt_raw)

    # 4. 核对每一对匹配人员的分包单位与岗位
    rows = []
    cnt = {
        "total_yjt": len(yjt_list),
        "total_ej": len(ej_list),
        "matched": len(matched_pairs),
        "consistent": 0,
        "unit_diff": 0,
        "post_diff": 0,
        "both_diff": 0,
        "only_yjt": len(only_yjt),
        "only_ej": len(only_ej),
    }

    for yp, ep in matched_pairs:
        u1 = _norm_unit(yp["unit"])
        u2 = _norm_unit(ep["unit"])
        unit_ok = (u1 == u2) if (u1 and u2) else (u1 == u2)
        ej_post_str = " / ".join(dict.fromkeys(ep["posts"])) or ep["post"]
        post_ok, post_reason = _posts_match(yp["post"], ej_post_str, strict_other=strict_other_post)

        reasons = []
        if not unit_ok:
            reasons.append(f"分包单位不符（易建通:{yp['unit']} ≠ e基建:{ep['unit']}）")
        if not post_ok:
            reasons.append(post_reason)

        if unit_ok and post_ok:
            status = "一致"
            level = "ok"
            cnt["consistent"] += 1
        elif (not unit_ok) and (not post_ok):
            status = "单位与岗位均不符"
            level = "err"
            cnt["both_diff"] += 1
        elif not unit_ok:
            status = "分包单位不符"
            level = "err"
            cnt["unit_diff"] += 1
        else:
            status = "岗位不符"
            level = "warn"
            cnt["post_diff"] += 1

        rows.append({
            "status": status,
            "level": level,
            "name": yp["name"],
            "idCard": yp["idCard"],
            "phone": yp["phone"],
            "yjtUnit": yp["unit"],
            "ejUnit": ep["unit"],
            "yjtPost": yp["post"],
            "ejPost": ej_post_str,
            "ejTeam": "、".join(ep["teams"]),
            "reason": "；".join(reasons) if reasons else "分包单位与岗位均一致",
        })

    for yp in only_yjt:
        rows.append({
            "status": "仅易建通存在",
            "level": "err",
            "name": yp["name"],
            "idCard": yp["idCard"],
            "phone": yp["phone"],
            "yjtUnit": yp["unit"],
            "ejUnit": "（e基建无此人）",
            "yjtPost": yp["post"],
            "ejPost": "",
            "ejTeam": "",
            "reason": "易建通有台账，但 e基建 2.0 班组中未找到该人员",
        })

    for ep in only_ej:
        non_ent_note = non_entered_map.get(ep["name"], "")
        rows.append({
            "status": "仅e基建存在",
            "level": "warn",
            "name": ep["name"],
            "idCard": ep["idCard"],
            "phone": ep["phone"],
            "yjtUnit": f"（易建通:{non_ent_note}）" if non_ent_note else "（易建通未入场/无记录）",
            "ejUnit": ep["unit"],
            "yjtPost": "",
            "ejPost": " / ".join(dict.fromkeys(ep["posts"])) or ep["post"],
            "ejTeam": "、".join(ep["teams"]),
            "reason": (
                f"易建通存在此人但{non_ent_note}"
                if non_ent_note
                else "e基建 2.0 班组有记录，但易建通中无此人（或未入场）"
            ),
        })

    order = {"单位与岗位均不符": 0, "分包单位不符": 1, "岗位不符": 2, "仅易建通存在": 3, "仅e基建存在": 4, "一致": 5}
    rows.sort(key=lambda r: (order.get(r["status"], 9), r["yjtUnit"] or r["ejUnit"], r["name"]))

    out_dir = Path(out_dir) if out_dir else (sgcc_env.default_output_dir() / "易建通核查台账")
    xlsx_path = _export_person_compare_excel(rows, cnt, out_dir / f"易建通与e基建人员核查_{time.strftime('%Y%m%d_%H%M%S')}.xlsx")
    brief = _build_person_brief(cnt, rows)
    return {"summary": cnt, "rows": rows, "brief": brief, "xlsx_path": str(xlsx_path)}


def _build_person_brief(cnt: dict, rows: list) -> str:
    lines = [
        f"【易建通 ↔ e基建 2.0 人员一致性核查 ({time.strftime('%Y-%m-%d %H:%M')})】",
        f"易建通 {cnt['total_yjt']} 人 vs e基建 {cnt['total_ej']} 人 | 匹配 {cnt['matched']} 人（完全一致 {cnt['consistent']} 人）",
        f"差异统计：单位与岗位均不符 {cnt['both_diff']} | 分包单位不符 {cnt['unit_diff']} | 岗位不符 {cnt['post_diff']} | 仅易建通 {cnt['only_yjt']} | 仅e基建 {cnt['only_ej']}",
    ]
    diffs = [r for r in rows if r["status"] != "一致"]
    if diffs:
        lines.append("")
        lines.append("差异异常明细（前30条）：")
        for idx, r in enumerate(diffs[:30], 1):
            lines.append(f"{idx}. [{r['status']}] {r['name']} - {r['reason']}")
        if len(diffs) > 30:
            lines.append(f"…其余 {len(diffs) - 30} 条请见 Excel 差异台账")
    return "\n".join(lines)


def _export_person_compare_excel(rows: list, summary: dict, out_path: Path) -> Path:
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb = openpyxl.Workbook()
    ws_diff = wb.active
    ws_diff.title = "差异异常"
    ws_all = wb.create_sheet("全部对比")
    ws_yjt = wb.create_sheet("仅易建通存在")
    ws_ej = wb.create_sheet("仅e基建存在")

    headers = ["核查结论", "姓名", "身份证号", "手机号", "易建通分包单位", "e基建分包单位", "易建通岗位", "e基建岗位", "e基建所属班组", "差异说明"]
    hdr_fill = PatternFill("solid", fgColor="1E3A5F")
    hdr_font = Font(name="微软雅黑", size=10, bold=True, color="FFFFFF")
    fill_ok = PatternFill("solid", fgColor="F0FDF4")
    fill_warn = PatternFill("solid", fgColor="FEF9C3")
    fill_err = PatternFill("solid", fgColor="FEE2E2")
    thin = Side(style="thin", color="D1D5DB")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    def _fill_sheet(ws, sub_rows):
        for i, h in enumerate(headers, 1):
            c = ws.cell(row=1, column=i, value=h)
            c.fill = hdr_fill
            c.font = hdr_font
            c.alignment = Alignment(horizontal="center", vertical="center")
            c.border = border
        ws.row_dimensions[1].height = 24
        for r_idx, r in enumerate(sub_rows, 2):
            vals = [r["status"], r["name"], r["idCard"], r["phone"], r["yjtUnit"], r["ejUnit"], r["yjtPost"], r["ejPost"], r["ejTeam"], r["reason"]]
            rf = fill_ok if r["level"] == "ok" else (fill_warn if r["level"] == "warn" else fill_err)
            for c_idx, v in enumerate(vals, 1):
                c = ws.cell(row=r_idx, column=c_idx, value=v)
                c.font = Font(name="微软雅黑", size=10, color=("991B1B" if r["level"] == "err" and c_idx in (1, 10) else "111827"))
                c.fill = rf
                c.alignment = Alignment(vertical="center", wrap_text=True)
                c.border = border
        for i, w in enumerate([16, 11, 20, 14, 28, 30, 14, 14, 24, 40], 1):
            ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w

    _fill_sheet(ws_diff, [r for r in rows if r["status"] != "一致"])
    _fill_sheet(ws_all, rows)
    _fill_sheet(ws_yjt, [r for r in rows if r["status"] == "仅易建通存在"])
    _fill_sheet(ws_ej, [r for r in rows if r["status"] == "仅e基建存在"])
    wb.save(out_path)
    return out_path


# ── 核心核查算法 2：易建通实时打卡 ↔ 日报计划系统一致性核查 ─────────────────

def _classify_punch_type(p: dict) -> str:
    """将易建通打卡记录归类为 work(作业点打卡) | nosignal(无信号补卡) | rest(休息打卡)。"""
    code = str(p.get("constructionSignType") if p.get("constructionSignType") is not None else "").strip()
    name = str(p.get("constructionSignTypeName") or "").strip()
    if code == "0" or "作业点" in name:
        return "work"
    if code == "1" or "无信号" in name or "补" in name:
        return "nosignal"
    if code == "2" or "休息" in name:
        return "rest"
    st = str(p.get("signWorkSiteTypeName") or "").strip()
    return "work" if "作业点" in st else "rest"


def compare_punch_vs_daily_plan(
    yjt_persons: list,
    punch_records: list,
    leave_records: list,
    daily_plan_data: dict,
    date_str: str,
    only_subcontractor: bool = True,
    out_dir=None,
) -> dict:
    """
    严格按用户图例配色执行实时打卡核查：
      - 黄色：日报计划内 + 作业点打卡（合规）
      - 绿色：非日报计划 + 休息打卡（合规）
      - 蓝色：无信号补卡（单独标蓝标注是否在日报计划内）
      - 红色：核查异常（无计划作业点打卡 / 计划内误打休息卡 / 计划内未打卡或已请假 / 非计划未打休息卡）
    """
    dt = str(date_str or "").strip() or time.strftime("%Y-%m-%d")
    plan_map = (daily_plan_data or {}).get("people_by_name") or {}

    # 1. 请假人员集合（按姓名 + 身份证特征）
    leave_names = {_clean_text(x.get("personName") or "") for x in (leave_records or []) if _clean_text(x.get("personName") or "")}

    # 2. 易建通在册分包人员档案（含全量兜底映射，防止日报计划人员因非“已入场”状态丢失单位与电话）
    yjt_info_by_name = {}
    yjt_all_by_name = {}
    for r in (yjt_persons or []):
        nm = _clean_text(r.get("personName") or "")
        if not nm:
            continue
        cst = str(r.get("checkStatusName") or "").strip()
        rec_info = {
            "name": nm,
            "unit": str(r.get("unitName") or "").strip(),
            "post": str(r.get("postName") or "").strip(),
            "phone": str(r.get("phoneNumber") or "").strip(),
            "checkStatus": cst,
        }
        if nm not in yjt_all_by_name:
            yjt_all_by_name[nm] = rec_info
        utype = str(r.get("userTypeName") or "").strip()
        if only_subcontractor and utype != "分包":
            continue
        if cst and cst != "已入场":
            continue
        yjt_info_by_name[nm] = rec_info

    # 3. 汇总每人当日打卡明细（含签退次数/时间、代签、异地、异常标记）
    punches_by_name = {}
    for p in (punch_records or []):
        utype = str(p.get("userTypeName") or "").strip()
        if only_subcontractor and utype and utype != "分包":
            continue
        nm = _clean_text(p.get("personName") or "")
        if not nm:
            continue
        kind = _classify_punch_type(p)
        try:
            so_cnt = int(p.get("signOutCount") or 0)
        except Exception:
            so_cnt = 0
        try:
            sub_in = int(p.get("isSupersedeSignIn") or 0)
        except Exception:
            sub_in = 0
        try:
            sub_out = int(p.get("isSupersedeSignOut") or 0)
        except Exception:
            sub_out = 0
        punches_by_name.setdefault(nm, []).append({
            "kind": kind,
            "kindLabel": {"work": "作业点打卡", "nosignal": "无信号补卡", "rest": "休息打卡"}[kind],
            "site": str(p.get("signWordSiteName") or "").strip(),
            "siteType": str(p.get("signWorkSiteTypeName") or "").strip(),
            "time": str(p.get("signTime") or "").strip(),
            "team": str(p.get("signTeamGroupName") or "").strip(),
            "unit": str(p.get("unitName") or "").strip(),
            "post": str(p.get("postName") or "").strip(),
            "signOutCount": so_cnt,
            "signOutTime": str(p.get("signOutTime") or p.get("signOutDate") or "").strip(),
            "isSupersedeSignIn": sub_in,
            "isSupersedeSignOut": sub_out,
            "isOffsite": str(p.get("isOffsiteSignName") or "").strip(),
            "abnormal": str(p.get("abnormalTypeName") or "").strip(),
        })
        if nm not in yjt_info_by_name:
            yjt_info_by_name[nm] = {
                "name": nm,
                "unit": str(p.get("unitName") or "").strip(),
                "post": str(p.get("postName") or "").strip(),
                "phone": str(p.get("phoneNumber") or "").strip(),
                "checkStatus": "",
            }

    # 4. 合并全集人物
    all_names = sorted(set(yjt_info_by_name.keys()) | set(plan_map.keys()) | set(punches_by_name.keys()))

    prio_map = {"work": 0, "nosignal": 1, "rest": 2}
    rows = []
    cnt = {
        "total": 0,
        "in_plan": 0,
        "out_plan": 0,
        "yellow_ok": 0,
        "green_ok": 0,
        "blue_nosignal": 0,
        "red_anomaly": 0,
        "gray_leave": 0,
        "unplanned_work": 0,
        "plan_not_punched": 0,
        "plan_wrong_rest": 0,
        "rest_not_punched": 0,
        "not_signed_in": 0,
        "signed_in_not_out": 0,
        "signed_out_ok": 0,
        "report_count": int((daily_plan_data or {}).get("report_count") or 0),
    }

    for nm in all_names:
        in_plan = nm in plan_map
        on_leave = nm in leave_names
        plist = punches_by_name.get(nm) or []
        info = yjt_info_by_name.get(nm) or yjt_all_by_name.get(nm) or {}
        plan_entries = plan_map.get(nm) or []

        cnt["total"] += 1
        if in_plan:
            cnt["in_plan"] += 1
        else:
            cnt["out_plan"] += 1

        # 主打卡类型：按 作业点 > 无信号补卡 > 休息打卡
        primary = min(plist, key=lambda x: prio_map.get(x["kind"], 9)) if plist else None
        punch_sites = "、".join(dict.fromkeys(x["site"] for x in plist if x["site"]))
        punch_times = " / ".join(x["time"][11:16] if len(x["time"]) >= 16 else x["time"] for x in plist if x["time"])
        punch_types_str = " + ".join(dict.fromkeys(f"{x['kindLabel']}({x['site'] or x['siteType']})" for x in plist)) or "未打卡"
        plan_team = "、".join(dict.fromkeys(e["team"] for e in plan_entries if e.get("team")))
        plan_pts = "、".join(dict.fromkeys(pt for e in plan_entries for pt in (e.get("points") or [])))

        # 签到 / 签退查证
        sub_in = any(x["isSupersedeSignIn"] == 1 for x in plist)
        max_so = max((x["signOutCount"] for x in plist), default=0)
        has_so = (max_so > 0) or any(x["signOutTime"] for x in plist)
        sub_so = any(x["isSupersedeSignOut"] == 1 for x in plist)

        if plist:
            sign_in_status = "已签到(代签)" if sub_in else "已签到"
        elif on_leave:
            sign_in_status = "请假中"
        else:
            sign_in_status = "未签到"

        if not plist:
            sign_out_status = "请假免签退" if on_leave else "未签退"
        elif primary["kind"] == "rest":
            sign_out_status = "已签退" if has_so else "休息(免签退)"
        else:
            if has_so:
                sign_out_status = (f"已签退({max_so}次)" if max_so > 1 else "已签退") + ("(代)" if sub_so else "")
            else:
                sign_out_status = "未签退"

        is_not_signed_in = (not plist) and (not on_leave)
        is_not_signed_out = bool(plist) and (primary["kind"] in ("work", "nosignal")) and (not has_so)
        if is_not_signed_in:
            cnt["not_signed_in"] += 1
        elif is_not_signed_out:
            cnt["signed_in_not_out"] += 1
        elif has_so:
            cnt["signed_out_ok"] += 1

        if in_plan:
            if primary and primary["kind"] == "work":
                color = "yellow"
                ok = True
                category = "日报计划 · 作业点打卡"
                # 附带核查打卡塔号与日报计划塔号是否一致
                p_towers = extract_towers(punch_sites)
                r_towers = extract_towers(plan_pts)
                if p_towers and r_towers and not (p_towers & r_towers):
                    note = f"已在作业点打卡（打卡点:{punch_sites} 与 日报点:{plan_pts} 位置不同，建议确认）"
                else:
                    note = "合规（在日报计划内，且已完成作业点打卡）"
                cnt["yellow_ok"] += 1
                sort_rank = 5
            elif primary and primary["kind"] == "nosignal":
                color = "blue"
                ok = True
                category = "无信号补卡（日报计划内）"
                note = "在日报计划内，已提交无信号补卡"
                cnt["blue_nosignal"] += 1
                sort_rank = 4
            elif primary and primary["kind"] == "rest":
                color = "red"
                ok = False
                category = "异常 · 日报计划误打休息卡"
                note = f"在日报计划内（{plan_pts or plan_team}），却打了休息卡！"
                cnt["red_anomaly"] += 1
                cnt["plan_wrong_rest"] += 1
                sort_rank = 2
            elif on_leave:
                color = "red"
                ok = False
                category = "异常 · 计划内人员已请假"
                note = f"在日报计划内（{plan_pts or plan_team}），但易建通显示请假中"
                cnt["red_anomaly"] += 1
                sort_rank = 2
            else:
                color = "red"
                ok = False
                category = "异常 · 日报计划未打卡"
                note = f"在日报计划内（{plan_pts or plan_team}），截至当前尚未作业点打卡"
                cnt["red_anomaly"] += 1
                cnt["plan_not_punched"] += 1
                sort_rank = 1
        else:
            if primary and primary["kind"] == "work":
                color = "red"
                ok = False
                category = "高危异常 · 无计划作业点打卡"
                note = f"不在当日日报计划内，却在作业点「{punch_sites}」打卡（无计划施工风险！）"
                cnt["red_anomaly"] += 1
                cnt["unplanned_work"] += 1
                sort_rank = 0
            elif primary and primary["kind"] == "nosignal":
                color = "blue"
                ok = True
                category = "无信号补卡（非日报计划）"
                note = "不在日报计划内，已提交无信号补卡"
                cnt["blue_nosignal"] += 1
                sort_rank = 4
            elif primary and primary["kind"] == "rest":
                color = "green"
                ok = True
                category = "非日报计划 · 休息打卡"
                note = "合规（非日报计划人员，已打休息卡）"
                cnt["green_ok"] += 1
                sort_rank = 6
            elif on_leave:
                color = "gray"
                ok = True
                category = "非日报计划 · 已请假"
                note = "不在日报计划内，易建通请假中（免打卡）"
                cnt["gray_leave"] += 1
                sort_rank = 7
            else:
                color = "red"
                ok = False
                category = "异常 · 非计划未打休息卡"
                note = "不在日报计划内，尚未打休息卡"
                cnt["red_anomaly"] += 1
                cnt["rest_not_punched"] += 1
                sort_rank = 3

        extra_notes = []
        if info.get("checkStatus") and info.get("checkStatus") != "已入场" and nm not in yjt_info_by_name:
            extra_notes.append(f"易建通状态:{info['checkStatus']}")
        if is_not_signed_out:
            extra_notes.append("尚未签退")
        if any(x["isOffsite"] == "是" or "异地" in x["isOffsite"] for x in plist):
            extra_notes.append("异地打卡")
        abn_list = [x["abnormal"] for x in plist if x["abnormal"]]
        if abn_list:
            extra_notes.append("系统异常:" + "、".join(dict.fromkeys(abn_list)))
        if extra_notes:
            note = note + "；" + "；".join(extra_notes)

        rows.append({
            "_sort": sort_rank,
            "color": color,
            "ok": ok,
            "category": category,
            "inPlan": "日报计划" if in_plan else "非日报计划",
            "punchStatus": primary["kindLabel"] if primary else ("请假中" if on_leave else "未打卡"),
            "signInStatus": sign_in_status,
            "signOutStatus": sign_out_status,
            "isNotSignedIn": is_not_signed_in,
            "isNotSignedOut": is_not_signed_out,
            "name": nm,
            "unit": info.get("unit", ""),
            "post": info.get("post", ""),
            "phone": info.get("phone", ""),
            "planTeam": plan_team or "—",
            "planPoints": plan_pts or "—",
            "punchSites": punch_sites or "—",
            "punchTimes": punch_times or "—",
            "punchDetail": punch_types_str,
            "note": note,
        })

    rows.sort(key=lambda r: (r["_sort"], r["unit"], r["name"]))
    for r in rows:
        r.pop("_sort", None)

    brief = _build_punch_brief(dt, cnt, rows)
    out_dir = Path(out_dir) if out_dir else (sgcc_env.default_output_dir() / "易建通核查台账")
    xlsx_path = _export_punch_audit_excel(rows, cnt, dt, out_dir / f"易建通实时打卡与日报核查_{dt}_{time.strftime('%H%M%S')}.xlsx")
    return {
        "date": dt,
        "summary": cnt,
        "rows": rows,
        "brief": brief,
        "xlsx_path": str(xlsx_path),
    }


def _build_punch_brief(dt: str, cnt: dict, rows: list) -> str:
    not_in_plan = sum(1 for r in rows if r.get("isNotSignedIn") and r.get("inPlan") == "日报计划")
    not_in_rest = sum(1 for r in rows if r.get("isNotSignedIn") and r.get("inPlan") != "日报计划")
    lines = [
        f"【易建通实时打卡 × 日报计划核查 ({dt})】",
        f"在册/涉检分包 {cnt['total']} 人（日报计划 {cnt['in_plan']} 人 / 非计划 {cnt['out_plan']} 人）",
        f"正常：日报作业点打卡(黄) {cnt['yellow_ok']} 人 | 休息打卡(绿) {cnt['green_ok']} 人 | 无信号补卡(蓝) {cnt['blue_nosignal']} 人 | 请假 {cnt['gray_leave']} 人",
        f"异常合计 {cnt['red_anomaly']} 人（无计划作业 {cnt['unplanned_work']} / 计划未打卡 {cnt['plan_not_punched']} / 误打休息 {cnt['plan_wrong_rest']} / 非计划未打休息 {cnt['rest_not_punched']}）",
        f"签到/签退：未签到 {cnt.get('not_signed_in', 0)} 人（计划内 {not_in_plan} / 非计划 {not_in_rest}）| 已签到未签退 {cnt.get('signed_in_not_out', 0)} 人",
    ]
    groups = [
        ("一、高危预警（非日报计划却在作业点打卡）：", [r for r in rows if r["category"].startswith("高危异常")]),
        ("二、日报计划内人员异常（未打卡 / 误打休息卡 / 请假）：", [r for r in rows if not r["ok"] and r["inPlan"] == "日报计划"]),
        ("三、无信号补卡人员：", [r for r in rows if r["color"] == "blue"]),
        ("四、已签到未签退人员（作业点/补卡）：", [r for r in rows if r.get("isNotSignedOut")]),
    ]
    for title, sub in groups:
        if sub:
            lines.append("")
            lines.append(title)
            for idx, r in enumerate(sub[:30], 1):
                lines.append(f"{idx}. {r['name']}（{r['unit'][:12]}）[{r['planPoints']} / 打卡:{r['punchSites']} | {r['signInStatus']}/{r['signOutStatus']}] -> {r['note']}")
            if len(sub) > 30:
                lines.append(f"…其余 {len(sub) - 30} 人请见 Excel 分色台账")
    return "\n".join(lines)


def _export_punch_audit_excel(rows: list, cnt: dict, date_str: str, out_path: Path) -> Path:
    """导出严格还原黄/绿/蓝/红图例的实时打卡核查分色 Excel 台账（含未签到/未签退查证页）。"""
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb = openpyxl.Workbook()
    ws_warn = wb.active
    ws_warn.title = "异常与补卡预警"
    ws_all = wb.create_sheet("全员分色台账")
    ws_sign = wb.create_sheet("未签到与未签退清单")

    # 严格还原用户图例配色
    fill_yellow = PatternFill("solid", fgColor="FFFF00")   # 日报计划 / 作业点打卡
    fill_green = PatternFill("solid", fgColor="92D050")    # 非日报计划 / 休息打卡
    fill_blue = PatternFill("solid", fgColor="00B0F0")     # 无信号补卡
    fill_red = PatternFill("solid", fgColor="FFC7CE")      # 异常预警
    fill_orange = PatternFill("solid", fgColor="FFEDD5")   # 已签到未签退
    fill_gray = PatternFill("solid", fgColor="F3F4F6")     # 请假
    hdr_fill = PatternFill("solid", fgColor="1E3A5F")
    hdr_font = Font(name="微软雅黑", size=10, bold=True, color="FFFFFF")
    thin = Side(style="thin", color="D1D5DB")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    headers = ["核查分类", "计划归属", "打卡方式", "签到状态", "签退状态", "姓名", "分包单位", "岗位", "手机号", "日报班组", "日报作业点", "实际打卡点位", "打卡时间", "核查结论"]

    def _build_sheet(ws, sub_rows, sign_mode: bool = False):
        # Row 1: 图例行（完全复刻用户发来的图例色块）
        legend_items = [
            (1, 2, f"日报计划·作业点打卡({cnt['yellow_ok']})", fill_yellow),
            (3, 4, f"非日报计划·休息打卡({cnt['green_ok']})", fill_green),
            (5, 6, f"无信号补卡({cnt['blue_nosignal']})", fill_blue),
            (7, 8, f"异常预警({cnt['red_anomaly']})", fill_red),
            (9, 14, f"统计日期：{date_str}（总 {cnt['total']} | 未签到 {cnt.get('not_signed_in', 0)} | 未签退 {cnt.get('signed_in_not_out', 0)}）", PatternFill("solid", fgColor="F8FAFC")),
        ]
        for c1, c2, txt, fl in legend_items:
            ws.merge_cells(start_row=1, start_column=c1, end_row=1, end_column=c2)
            cell = ws.cell(row=1, column=c1, value=txt)
            cell.fill = fl
            cell.font = Font(name="微软雅黑", size=10, bold=True, color="111827")
            cell.alignment = Alignment(horizontal="center", vertical="center")
            for cc in range(c1, c2 + 1):
                ws.cell(row=1, column=cc).border = border
        ws.row_dimensions[1].height = 24

        # Row 2: 表头
        for i, h in enumerate(headers, 1):
            c = ws.cell(row=2, column=i, value=h)
            c.fill = hdr_fill
            c.font = hdr_font
            c.alignment = Alignment(horizontal="center", vertical="center")
            c.border = border
        ws.row_dimensions[2].height = 24

        cmap = {"yellow": fill_yellow, "green": fill_green, "blue": fill_blue, "red": fill_red, "gray": fill_gray}
        for r_idx, r in enumerate(sub_rows, 3):
            vals = [
                r["category"], r["inPlan"], r["punchStatus"], r.get("signInStatus", ""), r.get("signOutStatus", ""),
                r["name"], r["unit"], r["post"], r["phone"], r["planTeam"], r["planPoints"], r["punchSites"], r["punchTimes"], r["note"],
            ]
            if sign_mode:
                rf = fill_red if r.get("isNotSignedIn") else fill_orange
            else:
                rf = cmap.get(r["color"], fill_gray)
            for c_idx, v in enumerate(vals, 1):
                c = ws.cell(row=r_idx, column=c_idx, value=v)
                c.fill = rf
                c.font = Font(name="微软雅黑", size=10, color=("991B1B" if r["color"] == "red" and c_idx in (1, 14) else "111827"))
                c.alignment = Alignment(vertical="center", wrap_text=True)
                c.border = border

        for i, w in enumerate([22, 12, 14, 13, 14, 10, 26, 14, 13, 20, 18, 18, 14, 40], 1):
            ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w

    _build_sheet(ws_warn, [r for r in rows if (not r["ok"]) or r["color"] == "blue" or r.get("isNotSignedOut")])
    _build_sheet(ws_all, rows)
    sign_rows = (
        [r for r in rows if r.get("isNotSignedIn") and r.get("inPlan") == "日报计划"]
        + [r for r in rows if r.get("isNotSignedIn") and r.get("inPlan") != "日报计划"]
        + [r for r in rows if r.get("isNotSignedOut")]
    )
    _build_sheet(ws_sign, sign_rows, sign_mode=True)
    wb.save(out_path)
    return out_path
