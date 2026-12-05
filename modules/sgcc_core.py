# -*- coding: utf-8 -*-
"""
e基建2.0 班组组建数据导出工具（极速接口并发版核心库）
=====================================================
流程：真实 Chrome/Edge(CDP，直连防代理干扰) → 登录 → 班组列表全量拉取 →
      复用前端 SM4 加密通道并发调用 queryMemberPage 接口 → 自动映射岗位字典 → Excel

提速原理：
  原版逐个班组跳转详情页等待 DOM 渲染，51 个班组需 3~4 分钟；
  本版本通过平台标准加密接口并发拉取（默认 10 并发），51 个班组仅需 5~10 秒！
  如遇平台前端大改版导致接口通道未找到，自动降级为原版详情页 DOM 抓取。
"""
import json
import os
import socket
import subprocess
import sys
import time
import urllib.request
from pathlib import Path

from playwright.sync_api import sync_playwright

import sgcc_browser
import sgcc_env

try:
    import psutil
except Exception:
    psutil = None

# 确保本机 CDP 探测不走系统/环境变量代理
for _k in ("NO_PROXY", "no_proxy"):
    _parts = [p.strip() for p in os.environ.get(_k, "").split(",") if p.strip()]
    for _h in ("localhost", "127.0.0.1", "::1"):
        if _h not in _parts:
            _parts.append(_h)
    os.environ[_k] = ",".join(_parts)

BASE = "https://dcp.sgcc.com.cn"
LOGIN_URL = BASE + "/login"
TEAM_ROUTE = "/base/safe/teamComponent"
DETAIL_ROUTE = "/base/safe/lookTeamDetail"
DEFAULT_PORT = 29333
LOG_FILE = sgcc_env.data_dir() / "run.log"
# 全局静默后台运行开关：True 时使用“真机 Chrome 离屏启动 + 任务栏隐藏”，
# 既 100% 绕过瑞数无头检测，又完全不在桌面/任务栏弹出浏览器窗口！
DEFAULT_SILENT = True
# 全局常驻浏览器开关：True 时整个工作台生命周期只启动一次 Chrome 并长期驻留复用，关闭软件时统一退出
PERSISTENT_BROWSER = False
_RESIDENT_PROC = None
_RESIDENT_PORT = None
_RESIDENT_KIND = ""
_RESIDENT_EXE = ""


def _clean_crash_state(profile_dir: Path):
    """
    彻底消除 Chrome/Edge 上次非正常退出留下的崩溃恢复标记，防止每次启动弹出「恢复页面？」弹窗。
    保留所有 Cookie 与登录态，仅修正 Preferences 的 exit_type/exited_cleanly。
    """
    if not profile_dir:
        return
    try:
        pref_file = Path(profile_dir) / "Default" / "Preferences"
        if pref_file.exists():
            raw = pref_file.read_text(encoding="utf-8", errors="ignore")
            data = json.loads(raw)
            prof = data.setdefault("profile", {})
            changed = False
            if prof.get("exit_type") != "Normal":
                prof["exit_type"] = "Normal"
                changed = True
            if prof.get("exited_cleanly") is not True:
                prof["exited_cleanly"] = True
                changed = True
            if changed:
                pref_file.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    except Exception:
        pass
    try:
        # 清理 Sessions 目录中的崩溃恢复快照文件（不影响 Cookies/LocalStorage）
        sess_dir = Path(profile_dir) / "Default" / "Sessions"
        if sess_dir.is_dir():
            for f in sess_dir.iterdir():
                if f.is_file() and (f.name.startswith("Session_") or f.name.startswith("Tabs_")):
                    try:
                        f.unlink()
                    except Exception:
                        pass
        for lk in ("SingletonLock", "SingletonSocket", "SingletonCookie", "Lockfile"):
            lp = Path(profile_dir) / lk
            if lp.exists() or lp.is_symlink():
                try:
                    lp.unlink()
                except Exception:
                    pass
    except Exception:
        pass


def _graceful_close_windows(pid: int):
    """在 Windows 上先给 Chrome 主窗口发送 WM_CLOSE，让浏览器优雅保存退出状态，避免触发崩溃恢复。"""
    if sys.platform != "win32" or not pid:
        return
    try:
        import ctypes
        user32 = ctypes.windll.user32
        WM_CLOSE = 0x0010
        WNDENUMPROC = ctypes.WINFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p)
        target_pids = {int(pid)}
        if psutil is not None:
            try:
                p = psutil.Process(int(pid))
                for ch in p.children(recursive=True):
                    target_pids.add(ch.pid)
            except Exception:
                pass

        def _cb(hwnd, _lparam):
            wp = ctypes.c_ulong()
            user32.GetWindowThreadProcessId(hwnd, ctypes.byref(wp))
            if wp.value in target_pids:
                user32.PostMessageW(hwnd, WM_CLOSE, 0, 0)
            return True

        user32.EnumWindows(WNDENUMPROC(_cb), 0)
    except Exception:
        pass


_RESIDENT_PROFILE_DIR = None


def shutdown_resident_browser():
    """退出工作台时优雅关闭常驻后台浏览器进程，不留孤儿进程且不触发崩溃恢复弹窗。"""
    global _RESIDENT_PROC, _RESIDENT_PORT, _RESIDENT_PROFILE_DIR
    proc = _RESIDENT_PROC
    prof = _RESIDENT_PROFILE_DIR
    _RESIDENT_PROC = None
    _RESIDENT_PORT = None
    if proc is not None:
        try:
            _graceful_close_windows(proc.pid)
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
        _clean_crash_state(prof)


def _hide_windows_for_pid(pid: int) -> int:
    """
    在 Windows 上将 Chrome 窗口移到屏幕外 (-32000,-32000) 并设为 TOOLWINDOW（从任务栏隐藏），
    同时保持窗口逻辑可见状态（不调用 SW_HIDE），确保 Chromium 正常渲染且 Playwright/瑞数 100% 通过！
    """
    if sys.platform != "win32" or not pid:
        return 0
    try:
        import ctypes
        user32 = ctypes.windll.user32
        GWL_EXSTYLE = -20
        WS_EX_TOOLWINDOW = 0x00000080
        WS_EX_APPWINDOW = 0x00040000
        SWP_NOZORDER = 0x0004
        SWP_NOACTIVATE = 0x0010
        SWP_FRAMECHANGED = 0x0020
        WNDENUMPROC = ctypes.WINFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p)
        target_pids = {int(pid)}
        if psutil is not None:
            try:
                p = psutil.Process(int(pid))
                for ch in p.children(recursive=True):
                    target_pids.add(ch.pid)
            except Exception:
                pass
        moved = 0

        def _cb(hwnd, _lparam):
            nonlocal moved
            wp = ctypes.c_ulong()
            user32.GetWindowThreadProcessId(hwnd, ctypes.byref(wp))
            if wp.value in target_pids and user32.IsWindowVisible(hwnd):
                ex = user32.GetWindowLongW(hwnd, GWL_EXSTYLE)
                new_ex = (ex | WS_EX_TOOLWINDOW) & ~WS_EX_APPWINDOW
                if new_ex != ex:
                    user32.SetWindowLongW(hwnd, GWL_EXSTYLE, new_ex)
                user32.SetWindowPos(hwnd, 0, -32000, -32000, 1440, 900, SWP_NOZORDER | SWP_NOACTIVATE | SWP_FRAMECHANGED)
                moved += 1
            return True

        user32.EnumWindows(WNDENUMPROC(_cb), 0)
        return moved
    except Exception:
        return 0

# 国网 e基建2.0 岗位编码内置兜底字典（运行时还会动态拉取 standardItem/listTree 合并最新字典）
BUILTIN_POST_MAP = {
    "0900101": "班组负责人",
    "0900102": "班组安全员",
    "0900103": "班组技术员",
    "0900104": "副班长",
    "0900105": "班组质检员",
    "0900106": "特种作业人员",
    "0900107": "一般作业人员",
    "6": "电工",
    "7": "焊工",
    "8": "机械操作工",
    "9": "钢筋工",
    "10": "架子工",
    "12": "高空作业人员",
    "13": "牵张机械操作手",
    "14": "压接工",
    "15": "防火封堵人员",
    "16": "高压试验工",
    "19": "调试工",
    "20": "起重作业人员",
    "21": "继保调试工",
    "22": "其他",
    "23": "测量员",
}

MANAGER_ORDER = {
    "0900101": 1,  # 班组负责人
    "0900104": 2,  # 副班长
    "0900102": 3,  # 班组安全员
    "0900103": 4,  # 班组技术员
    "0900105": 5,  # 班组质检员
}


def log(msg: str):
    line = f"[{time.strftime('%H:%M:%S')}] {msg}"
    try:
        print(line, flush=True)
    except Exception:
        pass
    try:
        with open(LOG_FILE, "a", encoding="utf-8") as f:
            f.write(line + "\n")
    except Exception:
        pass


def _port_free(port: int) -> bool:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        try:
            s.bind(("127.0.0.1", port))
            return True
        except OSError:
            return False


def _free_port(start: int = DEFAULT_PORT) -> int:
    for p in range(start, start + 50):
        if _port_free(p):
            return p
    raise RuntimeError(f"本机 {start}~{start + 49} 端口都被占用，无法启动浏览器调试端口")


def _norm(p: str) -> str:
    return os.path.normcase(os.path.normpath(str(p))).rstrip("\\/")


def _kill_orphans(profile_dir: Path) -> int:
    if not psutil:
        return 0
    target = _norm(profile_dir)
    killed = 0
    for proc in psutil.process_iter(["pid", "name", "cmdline"]):
        try:
            name = (proc.info.get("name") or "").lower()
            if not any(x in name for x in ("chrome", "msedge", "chromium")):
                continue
            for arg in proc.info.get("cmdline") or []:
                if arg.startswith("--user-data-dir="):
                    val = arg.split("=", 1)[1].strip('"')
                    if _norm(val) == target:
                        proc.kill()
                        killed += 1
                        break
        except Exception:
            pass
    if killed:
        log(f"已清理残留浏览器进程 {killed} 个")
        time.sleep(0.6)
    return killed


def _resolve_post_name(m: dict, post_map: dict) -> str:
    """将接口返回的 positionCode / workCode 映射为中文岗位名称。"""
    pos = str(m.get("positionCode") or "").strip()
    work = str(m.get("workCode") or "").strip()

    # 特种作业人员等优先展示具体工种（如 电工、焊工、机械操作工、起重作业人员）
    if work and work not in ("0900106",):
        codes = [c.strip() for c in work.split(",") if c.strip()]
        names = [post_map.get(c, c) for c in codes]
        if names:
            return "、".join(dict.fromkeys(names))

    # 其次看 postCodeList 里的具体工种
    pcl = m.get("postCodeList") or []
    if isinstance(pcl, list) and pcl:
        work_names = []
        for item in pcl:
            if not isinstance(item, dict):
                continue
            wcs = item.get("workCode") or []
            if isinstance(wcs, str):
                wcs = [w.strip() for w in wcs.split(",") if w.strip()]
            for w in wcs:
                if w and w != "0900106":
                    work_names.append(post_map.get(str(w), str(w)))
        if work_names:
            return "、".join(dict.fromkeys(work_names))

    if pos:
        return post_map.get(pos, pos)
    return ""


def _convert_api_members(raw_members: list, post_map: dict) -> list:
    """将 queryMemberPage 接口返回的成员列表转为导出所需的标准结构（管理人员在前、作业人员在后）。"""
    enriched = []
    for idx, m in enumerate(raw_members or []):
        if not isinstance(m, dict):
            continue
        name = str(m.get("realName") or m.get("name") or "").strip()
        if not name:
            continue
        pos = str(m.get("positionCode") or "").strip()
        order_key = (0, MANAGER_ORDER[pos], idx) if pos in MANAGER_ORDER else (1, 99, idx)
        enriched.append((
            order_key,
            {
                "name": name,
                "post": _resolve_post_name(m, post_map),
                "idCard": str(m.get("idCard") or "").strip(),
                "phone": str(m.get("mobile") or m.get("phone") or "").strip(),
                "attr": str(m.get("subcontractorTypeName") or m.get("attr") or "").strip(),
            },
        ))
    enriched.sort(key=lambda x: x[0])
    return [item for _, item in enriched]


class EjiJian:
    def __init__(
        self,
        account: str,
        password: str,
        unit: str = "外部单位",
        headless: bool = False,
        port: int = DEFAULT_PORT,
        profile_dir=None,
        work_dir=None,
        on_progress=None,
        browser_kind: str = "auto",
        browser_path: str = "",
        keep_browser: bool = False,
        concurrency: int = 10,
        silent=None,
    ):
        self.account = account
        self.password = password
        self.unit = unit or "外部单位"
        self.headless = headless
        self.silent = DEFAULT_SILENT if silent is None else bool(silent)
        self.port = port
        self.work_dir = Path(work_dir) if work_dir else sgcc_env.data_dir()
        self.profile_dir = Path(profile_dir) if profile_dir else None
        self.on_progress = on_progress or (lambda *a, **k: None)
        self.browser_kind = browser_kind
        self.browser_path = browser_path
        self.keep_browser = keep_browser
        self.concurrency = max(1, min(int(concurrency or 10), 20))

        self.proc = None
        self.pw = None
        self.browser = None
        self.page = None
        self.actual_browser_kind = ""
        self.actual_browser_path = ""
        self.last_mode = "api"

    def _cdp_alive(self, port: int) -> bool:
        opener = urllib.request.build_opener(urllib.request.ProxyHandler({}))
        try:
            with opener.open(f"http://127.0.0.1:{port}/json/version", timeout=1.2) as r:
                return b"Browser" in r.read()
        except Exception:
            return False

    def _launch(self, force_fresh: bool = False, force_kind: str = "", force_exe: str = ""):
        global _RESIDENT_PROC, _RESIDENT_PORT, _RESIDENT_KIND, _RESIDENT_EXE, _RESIDENT_PROFILE_DIR

        if force_fresh:
            shutdown_resident_browser()

        # 常驻模式：若已有存活的后台浏览器实例，直接复用，0 秒就绪！
        if PERSISTENT_BROWSER and not force_fresh and _RESIDENT_PORT and self._cdp_alive(_RESIDENT_PORT):
            self.port = _RESIDENT_PORT
            self.proc = _RESIDENT_PROC
            self.actual_browser_kind = _RESIDENT_KIND or "chrome"
            self.actual_browser_path = _RESIDENT_EXE
            if self.profile_dir is None and _RESIDENT_PROFILE_DIR is not None:
                self.profile_dir = _RESIDENT_PROFILE_DIR
            if self.silent and self.proc:
                _hide_windows_for_pid(self.proc.pid)
            return

        if force_exe:
            kind = force_kind or ("edge" if "edge" in force_exe.lower() else "chrome")
            exe = force_exe
        else:
            kind, exe = sgcc_browser.pick_browser(self.browser_kind, self.browser_path)
        self.actual_browser_kind = kind
        self.actual_browser_path = exe

        if self.profile_dir is None or (force_exe and self.profile_dir.name.endswith("-profile-api")):
            self.profile_dir = self.work_dir / f"{kind}-profile-api"
        self.profile_dir.mkdir(parents=True, exist_ok=True)

        _kill_orphans(self.profile_dir)
        # 启动前清除上次崩溃恢复标记，彻底杜绝「恢复页面？」弹窗
        _clean_crash_state(self.profile_dir)
        self.port = _free_port(self.port)

        args = [
            exe,
            f"--remote-debugging-port={self.port}",
            f"--user-data-dir={self.profile_dir}",
            "--remote-allow-origins=*",
            "--ignore-certificate-errors",
            "--disable-gpu-sandbox",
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
        ]
        if self.silent and not self.headless:
            args.extend(["--window-position=-32000,-32000", "--window-size=1440,900"])
        else:
            args.append("--start-maximized")
        # 注意：dcp.sgcc.com.cn 接入瑞数防护，无头模式易被拦截，仅在明确要求 headless 时开启
        if self.headless:
            args.append("--headless=new")
        args.append("about:blank")

        # 清除代理环境变量，避免本地代理拦截国网域名或 CDP 端口
        clean_env = {k: v for k, v in os.environ.items() if "proxy" not in k.lower()}

        creationflags = 0
        if sys.platform == "win32":
            creationflags = getattr(subprocess, "CREATE_NO_WINDOW", 0)

        for attempt in range(2):
            try:
                self.proc = subprocess.Popen(
                    args,
                    stdout=subprocess.DEVNULL,
                    stderr=subprocess.DEVNULL,
                    env=clean_env,
                    creationflags=creationflags,
                )
            except Exception as e:
                raise RuntimeError(
                    f"浏览器启动失败：{exe}\n{e}\n如果这台电脑装了安全软件，请把它加入白名单。"
                ) from e

            for _ in range(60):
                if self.silent and self.proc:
                    _hide_windows_for_pid(self.proc.pid)
                if self.proc.poll() is not None:
                    code = self.proc.returncode
                    if attempt == 0:
                        log(f"浏览器启动后立即退出（退出码 {code}），清理残留进程后重试…")
                        _kill_orphans(self.profile_dir)
                        _clean_crash_state(self.profile_dir)
                        break
                    raise RuntimeError(
                        f"浏览器已退出（退出码 {code}）：{exe}\n常见原因：缓存目录被占用或安全策略限制。"
                    )
                if self._cdp_alive(self.port):
                    if self.silent and self.proc:
                        _hide_windows_for_pid(self.proc.pid)
                    if PERSISTENT_BROWSER:
                        _RESIDENT_PROC = self.proc
                        _RESIDENT_PORT = self.port
                        _RESIDENT_KIND = self.actual_browser_kind
                        _RESIDENT_EXE = self.actual_browser_path
                        _RESIDENT_PROFILE_DIR = self.profile_dir
                    return
                time.sleep(0.35)
            else:
                self._terminate_proc()
                raise RuntimeError("浏览器调试端口没起来（等待 30 秒无响应）。请关闭浏览器后重试。")

    def _terminate_proc(self):
        if self.proc:
            try:
                _graceful_close_windows(self.proc.pid)
                self.proc.wait(timeout=3)
            except Exception:
                try:
                    self.proc.terminate()
                    self.proc.wait(timeout=2)
                except Exception:
                    try:
                        self.proc.kill()
                    except Exception:
                        pass
            self.proc = None
        if self.profile_dir:
            _clean_crash_state(self.profile_dir)

    def _pick_alive_page(self):
        """获取一个存活可用的页面；若原页面已关闭则自动新建。"""
        ctx = self.browser.contexts[0] if self.browser.contexts else self.browser.new_context()
        alive_pages = []
        for p in ctx.pages:
            try:
                if not p.is_closed():
                    alive_pages.append(p)
            except Exception:
                pass
        # 优先选择已经停留在 dcp.sgcc.com.cn 的页面
        for p in alive_pages:
            try:
                if "dcp.sgcc.com.cn" in (p.url or ""):
                    return p
            except Exception:
                pass
        return alive_pages[0] if alive_pages else ctx.new_page()

    def start(self):
        log(f"日志文件：{LOG_FILE}")
        cands = sgcc_browser.list_candidate_browsers(self.browser_kind, self.browser_path)
        last_err = None
        # 先复用常驻浏览器（1次）；若失败则按候选浏览器列表逐个切换尝试
        trials = [("", "", "", False)] + [(k, p, v, True) for (k, p, v) in cands]
        for idx, (ckind, cexe, cver, force_fresh) in enumerate(trials):
            try:
                self._launch(force_fresh=force_fresh, force_kind=ckind, force_exe=cexe)
                self.pw = sync_playwright().start()
                self.browser = self.pw.chromium.connect_over_cdp(f"http://127.0.0.1:{self.port}")
                self.page = self._pick_alive_page()
                log(f"浏览器就绪：{self.actual_browser_kind}  端口 {self.port}{'（后台静默）' if self.silent else ''}")
                if self.silent and self.proc:
                    _hide_windows_for_pid(self.proc.pid)
                return self
            except Exception as e:
                last_err = e
                try:
                    if self.browser:
                        self.browser.close()
                except Exception:
                    pass
                try:
                    if self.pw:
                        self.pw.stop()
                except Exception:
                    pass
                self.browser = None
                self.pw = None
                self.page = None
                shutdown_resident_browser()
                if idx + 1 < len(trials):
                    nxt_k, _, nxt_v, _ = trials[idx + 1]
                    log(f"浏览器连接异常（{type(e).__name__}），正在尝试切换 {nxt_k} ({nxt_v})…")
                    time.sleep(0.4)
        err_str = str(last_err)
        if "setDownloadBehavior" in err_str or "Protocol error" in err_str:
            raise RuntimeError(
                f"当前电脑的 Chrome/Edge 版本过旧或不支持自动化调试协议（{err_str}）。\n"
                f"请将 Chrome 或 Microsoft Edge 升级至最新版本后重试。"
            ) from last_err
        raise RuntimeError(f"连接浏览器失败：{last_err}\n请先关闭残留浏览器窗口再试。") from last_err

    def close(self):
        try:
            if self.browser:
                self.browser.close()
        except Exception:
            pass
        try:
            if self.pw:
                self.pw.stop()
        except Exception:
            pass
        self.browser = None
        self.pw = None
        self.page = None
        if not self.keep_browser and not PERSISTENT_BROWSER:
            self._terminate_proc()

    def __enter__(self):
        return self.start()

    def __exit__(self, exc_type, exc, tb):
        self.close()

    def _ensure_alive_page(self):
        """确保 self.page 处于打开且可交互状态；若已关闭则自动新建页面或重建常驻浏览器。"""
        try:
            if self.page is not None and not self.page.is_closed():
                return self.page
        except Exception:
            pass
        try:
            if self.browser is not None:
                self.page = self._pick_alive_page()
                return self.page
        except Exception:
            pass
        # 浏览器连接已彻底断开，自动重启常驻实例
        log("检测到常驻浏览器页面已关闭，正在自动重建连接…")
        try:
            if self.browser:
                self.browser.close()
        except Exception:
            pass
        try:
            if self.pw:
                self.pw.stop()
        except Exception:
            pass
        self.browser = None
        self.pw = None
        self.page = None
        self.start()
        return self.page

    def _profile_account_file(self) -> Path:
        base = self.profile_dir or _RESIDENT_PROFILE_DIR or self.work_dir
        return Path(base) / "last_account.txt"

    def _get_saved_profile_account(self) -> str:
        try:
            p = self._profile_account_file()
            return p.read_text(encoding="utf-8").strip() if p.exists() else ""
        except Exception:
            return ""

    def _save_profile_account(self, acc: str):
        try:
            p = self._profile_account_file()
            p.parent.mkdir(parents=True, exist_ok=True)
            p.write_text(str(acc or "").strip(), encoding="utf-8")
        except Exception:
            pass

    def _clear_browser_session(self):
        """切换账号时彻底清理常驻浏览器的 Cookie 与前端缓存，防止旧账号会话串号。"""
        try:
            if self.page and not self.page.is_closed():
                try:
                    self.page.context.clear_cookies()
                except Exception:
                    pass
                try:
                    self.page.evaluate("() => { try { localStorage.clear(); sessionStorage.clear(); } catch (e) {} }")
                except Exception:
                    pass
        except Exception:
            pass

    def is_logged_in(self, verify_session: bool = True) -> bool:
        try:
            if not self.page or self.page.is_closed():
                return False
            # 若已切换为新账号，绝不复用旧账号的登录态！
            saved_acc = self._get_saved_profile_account()
            cur_acc = str(self.account or "").strip()
            if cur_acc and saved_acc and saved_acc != cur_acc:
                log(f"检测到 e基建账号已切换（{saved_acc} → {cur_acc}），清理旧会话重新登录…")
                self._clear_browser_session()
                return False
            url = self.page.url or ""
            if ("dcp.sgcc.com.cn" not in url) or ("/login" in url):
                return False
            if not verify_session:
                return True
            # 轻量级接口探活：确认常驻浏览器的 Token 尚未过期且与当前账号一致
            res = self.page.evaluate(
                """async () => {
                    try {
                        let vFn = null;
                        for (const el of document.querySelectorAll('*')) {
                            if (el.__vue__ && el.__vue__.$fn && typeof el.__vue__.$fn.postObj === 'function') {
                                vFn = el.__vue__.$fn;
                                break;
                            }
                        }
                        if (!vFn) return { ok: false };
                        const opt = { isEncrypt: true, hideErrorMsg: true, hideBizMsg: true, resType: 'undefine' };
                        const r = await vFn.postObj('/ebuild2-agg-frame-workbench/v1/permission/common/getMyInfo', {}, opt);
                        if (!(r && r.success && r.data)) return { ok: false };
                        const d = r.data || {};
                        const uname = String(d.userName || d.loginName || d.account || d.userCode || '').trim();
                        return { ok: true, uname };
                    } catch (e) {
                        return { ok: false };
                    }
                }"""
            ) or {}
            if not res.get("ok"):
                log("检测到常驻浏览器登录态已过期，将自动重新登录…")
                return False
            live_u = str(res.get("uname") or "").strip()
            if cur_acc and live_u and live_u.lower() != cur_acc.lower():
                log(f"检测到浏览器当前在线账号（{live_u}）≠ 目标账号（{cur_acc}），清理旧会话重新登录…")
                self._clear_browser_session()
                return False
            if cur_acc and not saved_acc:
                self._save_profile_account(cur_acc)
            return True
        except Exception:
            return False

    def login(self) -> bool:
        page = self._ensure_alive_page()
        saved_acc = self._get_saved_profile_account()
        cur_acc = str(self.account or "").strip()
        if cur_acc and saved_acc and saved_acc != cur_acc:
            self._clear_browser_session()
        log("打开登录页…")
        try:
            page.goto(LOGIN_URL, wait_until="domcontentloaded", timeout=60000)
        except Exception as e:
            err_s = str(e)
            if "err_aborted" in err_s.lower():
                log("登录页导航被重定向打断（ERR_ABORTED），等待后重试…")
                page.wait_for_timeout(1500)
                if "/login" not in (page.url or "") and "dcp.sgcc.com.cn" in (page.url or ""):
                    log("已自动跳转到登录态页面")
                    return True
                page.goto(LOGIN_URL, wait_until="domcontentloaded", timeout=60000)
            elif "closed" in err_s.lower() or "target" in err_s.lower():
                log("页面在导航过程中关闭，正在自动重建页面并重试打开登录页…")
                self.page = None
                page = self._ensure_alive_page()
                page.goto(LOGIN_URL, wait_until="load", timeout=60000)
            else:
                msg = err_s.splitlines()[0][:200]
                raise RuntimeError(
                    f"打不开登录页，请确认这台电脑能正常访问 dcp.sgcc.com.cn（内网/VPN/代理可能没连上）。\n原始错误：{msg}"
                ) from e

        page.wait_for_timeout(2500)
        if "/login" not in page.url:
            log("已处于登录状态，跳过登录")
            return True

        try:
            page.locator("div.companyBox").first.click(timeout=10000)
            page.wait_for_timeout(700)
            page.locator("li.tab_item3").first.click(timeout=5000)
            page.wait_for_timeout(600)
            page.locator("li.companya", has_text=self.unit).first.click(timeout=5000)
            page.wait_for_timeout(500)
        except Exception as e:
            log(f"单位选择提示：{e}")

        page.get_by_placeholder("请输入账号").fill(self.account)
        page.get_by_placeholder("请输入密码").fill(self.password)
        page.locator("button.login-button").first.click()

        ok = False
        for _ in range(35):
            if "/login" not in page.url:
                ok = True
                break
            page.wait_for_timeout(500)
        if ok:
            self._save_profile_account(self.account)
            page.wait_for_timeout(1500)
        log("登录成功" if ok else "登录失败")
        return ok

    def ensure_login(self) -> bool:
        if self.is_logged_in(verify_session=True):
            return True
        for attempt in range(2):
            try:
                if self.login():
                    return True
            except Exception as e:
                if attempt == 0 and ("closed" in str(e).lower() or "destroyed" in str(e).lower()):
                    log(f"登录过程遇到页面异常（{type(e).__name__}），自动重建浏览器重试…")
                    shutdown_resident_browser()
                    self.page = None
                    self._ensure_alive_page()
                    continue
                raise
            time.sleep(1.5)
        return False

    def push_route(self, route: str) -> str:
        return self.page.evaluate(
            """(r) => {
                const els = [...document.querySelectorAll('*')].filter(e => e.__vue__ && e.__vue__.$router);
                if (!els.length) return 'no-router';
                els[0].__vue__.$router.push(r).catch(() => {});
                return 'ok';
            }""",
            route,
        )

    def fetch_all_teams(self) -> list:
        """进入班组列表页，一次拉取全量班组清单（含 id）。"""
        page = self.page
        self.push_route(TEAM_ROUTE)
        page.wait_for_selector("tbody tr", timeout=35000)
        page.wait_for_timeout(1000)

        ret = page.evaluate(
            """() => {
                const v = [...document.querySelectorAll('*')].map(e => e.__vue__)
                            .find(x => x && x.$options && x.$options.name === 'teamComponent');
                if (!v) return -1;
                v.pagination.pageSize = 500;
                v.pagination.current = 1;
                v.getList();
                return (v.dataSource || []).length;
            }"""
        )
        if ret == -1:
            raise RuntimeError("未找到班组列表组件（teamComponent），请确认当前账号有班组组建菜单权限。")

        total = 0
        for _ in range(40):
            info = page.evaluate(
                """() => {
                    const v = [...document.querySelectorAll('*')].map(e => e.__vue__)
                                .find(x => x && x.$options && x.$options.name === 'teamComponent');
                    return v ? {
                        len: (v.dataSource || []).length,
                        total: (v.pagination && v.pagination.total) || 0,
                        loading: !!v.loading
                    } : {len: 0, total: 0, loading: true};
                }"""
            )
            total = info.get("total", 0)
            if total > 0 and info.get("len", 0) >= total and not info.get("loading"):
                break
            page.wait_for_timeout(300)

        teams = page.evaluate(
            """() => {
                const v = [...document.querySelectorAll('*')].map(e => e.__vue__)
                            .find(x => x && x.$options && x.$options.name === 'teamComponent');
                return v ? JSON.parse(JSON.stringify(v.dataSource || [])) : [];
            }"""
        )
        log(f"班组清单：{len(teams)} 个（接口总数 {total}）")
        self.on_progress("teams", len(teams), total or len(teams))
        return teams

    def _init_api_channel(self, probe_team_id: str) -> dict:
        """在浏览器上下文中动态定位平台 SM4 加密 POST 函数并拉取岗位字典。"""
        return self.page.evaluate(
            """async (probeTid) => {
                const jpKeys = Object.keys(window).filter(k => k.includes('webpackJsonp'));
                let wpReq = null;
                for (const jk of jpKeys) {
                    const arr = window[jk];
                    if (!arr || typeof arr.push !== 'function') continue;
                    try {
                        const id = '__sgcc_api_' + Date.now() + '_' + Math.random().toString(36).slice(2);
                        arr.push([[id], { [id]: (m, e, r) => { wpReq = r; } }, [[id]]]);
                        if (wpReq && wpReq.c) break;
                    } catch (e) {}
                }
                if (!wpReq || !wpReq.c) return { ok: false, reason: 'no webpackJsonp' };

                const cands = [];
                for (const modId of Object.keys(wpReq.c)) {
                    const exp = wpReq.c[modId] && wpReq.c[modId].exports;
                    if (!exp || typeof exp !== 'object') continue;
                    for (const k of Object.keys(exp)) {
                        try {
                            const fn = exp[k];
                            if (typeof fn !== 'function') continue;
                            const s = fn.toString();
                            if (s.includes('isEncrypt') && s.includes('hideErrorMsg') && s.includes('hideBizMsg')) {
                                if (!cands.includes(fn)) cands.push(fn);
                            }
                        } catch (e) {}
                    }
                }
                const opt = { isEncrypt: true, hideErrorMsg: true, hideBizMsg: true, resType: 'undefine' };
                let postFn = null;
                let probeData = null;
                for (const fn of cands) {
                    try {
                        const r = await fn('/ebuild2-domain-security-work/v1/team/queryMemberPage', {
                            huvFlag: '1',
                            teamId: probeTid,
                        }, opt);
                        if (r && r.success && Array.isArray(r.data)) {
                            postFn = fn;
                            probeData = r.data;
                            break;
                        }
                    } catch (e) {}
                }
                if (!postFn) return { ok: false, reason: 'no working postFn' };

                window.__SGCC_POST_FN = postFn;
                window.__SGCC_POST_OPT = opt;

                const postMap = {};
                try {
                    const dRes = await postFn('/ebuild2-common-system-general/standardItem/listTree', {
                        identifyCode: '3d165da260404b74a9c24cfbe8b1c2f6',
                    }, opt);
                    const walk = (n) => {
                        if (!n) return;
                        if (Array.isArray(n)) { n.forEach(walk); return; }
                        if (n.itemCode && n.itemName) postMap[String(n.itemCode)] = String(n.itemName);
                        if (Array.isArray(n.children)) n.children.forEach(walk);
                    };
                    walk(dRes && dRes.data);
                } catch (e) {}

                return { ok: true, postMap, probeData };
            }""",
            probe_team_id,
        )

    def _fetch_members_batch_api(self, team_ids: list) -> dict:
        """并发调用 queryMemberPage 拉取一批班组的人员列表（带单条重试）。"""
        return self.page.evaluate(
            """async (tids) => {
                const postFn = window.__SGCC_POST_FN;
                const opt = window.__SGCC_POST_OPT || { isEncrypt: true, hideErrorMsg: true, hideBizMsg: true, resType: 'undefine' };
                const out = {};
                await Promise.all(tids.map(async (tid) => {
                    let lastErr = '';
                    for (let attempt = 0; attempt < 3; attempt++) {
                        try {
                            const r = await postFn('/ebuild2-domain-security-work/v1/team/queryMemberPage', {
                                huvFlag: '1',
                                teamId: tid,
                            }, opt);
                            if (r && r.success && Array.isArray(r.data)) {
                                out[tid] = { ok: true, data: r.data };
                                return;
                            }
                            lastErr = JSON.stringify(r || {}).slice(0, 160);
                        } catch (e) {
                            lastErr = typeof e === 'object' ? JSON.stringify(e).slice(0, 160) : String(e);
                        }
                        await new Promise(res => setTimeout(res, 300 * (attempt + 1)));
                    }
                    out[tid] = { ok: false, error: lastErr, data: [] };
                }));
                return out;
            }""",
            team_ids,
        )

    def _fetch_team_members_dom(self, team_id: str, expected: int = 0) -> list:
        """兜底方案：当接口通道不可用时，回退到原版详情页 DOM 抓取。"""
        page = self.page
        old_search = page.evaluate("() => location.search")
        self.push_route(f"{DETAIL_ROUTE}?id={team_id}")
        for _ in range(30):
            if page.evaluate("(o) => location.search !== o && location.href.includes('lookTeamDetail')", old_search):
                break
            page.wait_for_timeout(300)
        for _ in range(25):
            rows = page.evaluate(
                """() => {
                    const out = [];
                    let heads = null;
                    [...document.querySelectorAll('table')].forEach(t => {
                        const ths = [...t.querySelectorAll('thead th')].map(e => e.innerText.trim());
                        if (ths.length) { heads = ths; return; }
                        const trs = [...t.querySelectorAll('tbody tr.ant-table-row')];
                        if (!trs.length || !heads) return;
                        const nameIdx = heads.indexOf('姓名');
                        if (nameIdx < 0) return;
                        const postIdx = heads.indexOf('人员岗位');
                        const idIdx = heads.indexOf('身份证号');
                        const telIdx = heads.indexOf('联系方式');
                        const attrIdx = heads.indexOf('人员属性');
                        trs.forEach(tr => {
                            const tds = [...tr.querySelectorAll('td')];
                            if (!tds.length) return;
                            const off = tds.length - heads.length;
                            const cell = i => (i >= 0 && tds[i + off]) ? tds[i + off].innerText.trim() : '';
                            const name = cell(nameIdx);
                            if (!name || name === '暂无数据') return;
                            out.push({
                                name,
                                post: cell(postIdx),
                                idCard: cell(idIdx),
                                phone: cell(telIdx),
                                attr: cell(attrIdx),
                            });
                        });
                    });
                    return out;
                }"""
            )
            if rows and (expected <= 0 or len(rows) >= expected):
                return rows
            page.wait_for_timeout(400)
        return []

    def crawl(self, out_json=None) -> list:
        t_start = time.time()
        teams = self.fetch_all_teams()
        total = len(teams)
        if not total:
            log("未获取到任何班组数据")
            return []

        log(f"班组清单完成：{total} 个，开始接口并发拉取各班组人员（并发度 {self.concurrency}）…")
        first_tid = teams[0].get("id")
        init_res = self._init_api_channel(first_tid) if first_tid else {"ok": False}

        result = []
        if init_res.get("ok"):
            self.last_mode = "api"
            post_map = dict(BUILTIN_POST_MAP)
            post_map.update(init_res.get("postMap") or {})
            log(f"接口加密通道就绪（岗位字典 {len(post_map)} 项），正在极速拉取…")

            # 第一个班组已经在探测时拿到，直接复用
            cached = {first_tid: {"ok": True, "data": init_res.get("probeData") or []}}
            remaining_ids = [t.get("id") for t in teams[1:] if t.get("id")]

            done = 1
            t0 = teams[0]
            m0 = _convert_api_members(cached[first_tid]["data"], post_map)
            rec0 = dict(t0)
            rec0["members"] = m0
            result.append(rec0)
            self.on_progress("detail", done, total, t0.get("workingTeamName", ""), len(m0))

            # 分批并发拉取剩余班组
            team_by_id = {t.get("id"): t for t in teams}
            for i in range(0, len(remaining_ids), self.concurrency):
                batch_ids = remaining_ids[i : i + self.concurrency]
                batch_res = self._fetch_members_batch_api(batch_ids)
                for tid in batch_ids:
                    t = team_by_id[tid]
                    info = batch_res.get(tid) or {"ok": False, "data": []}
                    if info.get("ok"):
                        members = _convert_api_members(info["data"], post_map)
                    else:
                        log(f"  [{t.get('workingTeamName', '')}] 接口重试失败（{info.get('error', '')}），自动改用页面兜底")
                        members = self._fetch_team_members_dom(tid, int(t.get("menberNum") or 0))
                    rec = dict(t)
                    rec["members"] = members
                    result.append(rec)
                    done += 1
                    name = t.get("workingTeamName", "")
                    log(f"[{done}/{total}] {name}：{len(members)} 人")
                    self.on_progress("detail", done, total, name, len(members))
        else:
            self.last_mode = "dom"
            log(f"未定位到前端接口通道（{init_res.get('reason', '')}），自动降级为详情页逐个抓取…")
            for i, t in enumerate(teams, 1):
                tid = t.get("id")
                name = t.get("workingTeamName", "")
                members = self._fetch_team_members_dom(tid, int(t.get("menberNum") or 0)) if tid else []
                rec = dict(t)
                rec["members"] = members
                result.append(rec)
                log(f"[{i}/{total}] {name}：{len(members)} 人")
                self.on_progress("detail", i, total, name, len(members))

        elapsed = time.time() - t_start
        total_members = sum(len(r.get("members") or []) for r in result)
        log(f"采集完成：共 {len(result)} 个班组 / {total_members} 人，耗时 {elapsed:.1f} 秒（模式：{self.last_mode}）")

        if out_json:
            Path(out_json).write_text(json.dumps(result, ensure_ascii=False, indent=1), encoding="utf-8")
        return result
