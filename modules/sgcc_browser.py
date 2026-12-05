# -*- coding: utf-8 -*-
"""自动查找本机 Chrome / Edge 浏览器，按版本号择优并提供备选切换列表。"""
import ctypes
import os
import shutil
from pathlib import Path

try:
    import winreg
except ImportError:
    winreg = None


def _reg_app_path(exe_name: str) -> str:
    if not winreg:
        return ""
    roots = [winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER]
    sub = rf"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\{exe_name}"
    for root in roots:
        try:
            with winreg.OpenKey(root, sub) as k:
                val, _ = winreg.QueryValueEx(k, "")
                if val and os.path.isfile(val):
                    return val
        except OSError:
            pass
    return ""


def get_file_version(path: str) -> tuple:
    """读取 Windows PE 文件版本号 (major, minor, build, rev)，失败返回 ()。"""
    try:
        size = ctypes.windll.version.GetFileVersionInfoSizeW(path, None)
        if not size:
            return ()
        res = ctypes.create_string_buffer(size)
        if not ctypes.windll.version.GetFileVersionInfoW(path, None, size, res):
            return ()
        lptr = ctypes.c_void_p()
        u_len = ctypes.c_uint()
        if not ctypes.windll.version.VerQueryValueW(res, "\\", ctypes.byref(lptr), ctypes.byref(u_len)):
            return ()

        class _VS_FIXEDFILEINFO(ctypes.Structure):
            _fields_ = [
                ("dwSignature", ctypes.c_uint32),
                ("dwStrucVersion", ctypes.c_uint32),
                ("dwFileVersionMS", ctypes.c_uint32),
                ("dwFileVersionLS", ctypes.c_uint32),
            ]

        info = ctypes.cast(lptr, ctypes.POINTER(_VS_FIXEDFILEINFO)).contents
        return (
            info.dwFileVersionMS >> 16,
            info.dwFileVersionMS & 0xFFFF,
            info.dwFileVersionLS >> 16,
            info.dwFileVersionLS & 0xFFFF,
        )
    except Exception:
        return ()


def detect_browsers() -> list:
    """检测本机所有可用的 Chrome / Edge，按版本号与兼容度降序排序。"""
    candidates = [
        ("chrome", "chrome", [
            r"C:\Program Files\Google\Chrome\Application\chrome.exe",
            r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
            os.path.expandvars(r"%LOCALAPPDATA%\Google\Chrome\Application\chrome.exe"),
            _reg_app_path("chrome.exe"),
            shutil.which("chrome") or "",
        ]),
        ("edge", "msedge", [
            r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
            r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
            os.path.expandvars(r"%LOCALAPPDATA%\Microsoft\Edge\Application\msedge.exe"),
            _reg_app_path("msedge.exe"),
            shutil.which("msedge") or "",
        ]),
    ]
    seen = set()
    found = []
    for kind, name, paths in candidates:
        for p in paths:
            if not p:
                continue
            rp = str(Path(p))
            low = rp.lower()
            if low not in seen and os.path.isfile(rp):
                seen.add(low)
                ver = get_file_version(rp)
                major = ver[0] if ver else 0
                found.append({
                    "kind": kind,
                    "name": name,
                    "path": rp,
                    "version": ver,
                    "major": major,
                    "version_str": ".".join(str(x) for x in ver) if ver else "unknown",
                })
    # 优先主版本 >= 95 的浏览器；同满足时优先高版本（同版本 Chrome 略优先）
    found.sort(key=lambda b: (1 if b["major"] >= 95 else 0, b["major"], 1 if b["kind"] == "chrome" else 0), reverse=True)
    return found


def list_candidate_browsers(prefer_kind: str = "auto", custom_path: str = "") -> list:
    """返回按优先级排好序的 (kind, path, version_str) 列表，用于故障切换。"""
    ordered = []
    seen = set()
    if custom_path and os.path.isfile(custom_path):
        kind = "edge" if "edge" in custom_path.lower() else "chrome"
        ver = get_file_version(custom_path)
        ver_str = ".".join(str(x) for x in ver) if ver else "unknown"
        ordered.append((kind, custom_path, ver_str))
        seen.add(custom_path.lower())
    browsers = detect_browsers()
    if not browsers and not ordered:
        raise RuntimeError("没有找到 Chrome 或 Edge 浏览器，请先安装最新版 Chrome 或 Microsoft Edge。")
    if prefer_kind and prefer_kind not in ("auto", "自动选择"):
        for b in browsers:
            if (b["kind"] == prefer_kind or b["name"] == prefer_kind) and b["path"].lower() not in seen:
                ordered.append((b["kind"], b["path"], b["version_str"]))
                seen.add(b["path"].lower())
    for b in browsers:
        if b["path"].lower() not in seen:
            ordered.append((b["kind"], b["path"], b["version_str"]))
            seen.add(b["path"].lower())
    return ordered


def pick_browser(prefer_kind: str = "auto", custom_path: str = "") -> tuple:
    cands = list_candidate_browsers(prefer_kind, custom_path)
    return cands[0][0], cands[0][1]
