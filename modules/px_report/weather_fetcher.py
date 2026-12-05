import base64
import io
import json
import os
import shutil
import socket
import subprocess
import tempfile
import time
import urllib.parse
import urllib.request
from typing import Callable, Optional

import websocket
from PIL import Image


WEATHER_CITIES = [
    {
        "key": "yanyuan",
        "name": "盐源县",
        "lon": "101.509",
        "lat": "27.424",
    },
    {
        "key": "xichang",
        "name": "西昌市",
        "lon": "102.16699981689453",
        "lat": "27.79400062561035",
    },
]


def find_chromium_browser() -> str:
    """Locate locally installed Microsoft Edge or Google Chrome executable."""
    candidates = [
        r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
        os.path.expandvars(r"%LOCALAPPDATA%\Microsoft\Edge\Application\msedge.exe"),
        r"C:\Program Files\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
        os.path.expandvars(r"%LOCALAPPDATA%\Google\Chrome\Application\chrome.exe"),
    ]
    for p in candidates:
        if p and os.path.exists(p):
            return p
    for cmd in ("msedge", "chrome"):
        found = shutil.which(cmd)
        if found:
            return found
    raise RuntimeError("未在本机找到 Microsoft Edge 或 Google Chrome 浏览器，无法自动抓取天气截图。")


def _get_free_port() -> int:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.bind(("127.0.0.1", 0))
        return s.getsockname()[1]


def build_msn_weather_url(city_name: str, lon: str, lat: str) -> str:
    loc_obj = {
        "l": city_name,
        "r": "四川省",
        "r2": "凉山彝族自治州",
        "c": "中华人民共和国",
        "i": "CN",
        "g": "zh-cn",
        "x": str(lon),
        "y": str(lat),
    }
    b64 = base64.b64encode(
        json.dumps(loc_obj, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
    ).decode("ascii")
    return (
        "https://www.msn.cn/zh-cn/weather/life/"
        "in-%E5%9B%9B%E5%B7%9D%E7%9C%81,%E5%87%89%E5%B1%B1%E5%BD%9D%E6%97%8F%E8%87%AA%E6%B2%BB%E5%B7%9E"
        f"?loc={urllib.parse.quote(b64)}&weadegreetype=C"
    )


def fetch_weather_screenshots(
    width_cm: float = 15.60,
    height_cm: float = 9.57,
    progress_cb: Optional[Callable[[str], None]] = None,
) -> dict[str, bytes]:
    """
    Use system Edge/Chrome headless + CDP to capture MSN weather '户外运动' cards
    for 盐源县 and 西昌市 at the exact Word aspect ratio.
    Returns dict: {"盐源县": png_bytes, "西昌市": png_bytes}
    """
    def emit(msg: str):
        if progress_cb:
            progress_cb(msg)

    browser_exe = find_chromium_browser()
    port = _get_free_port()
    user_dir = tempfile.mkdtemp(prefix="px2_weather_cdp_")
    target_ratio = float(width_cm) / float(height_cm)

    emit(f"正在启动后台浏览器抓取天气（{os.path.basename(browser_exe)}）...")

    creationflags = 0
    if os.name == "nt":
        creationflags = subprocess.CREATE_NO_WINDOW

    proc = subprocess.Popen(
        [
            browser_exe,
            f"--remote-debugging-port={port}",
            f"--user-data-dir={user_dir}",
            "--headless=new",
            "--disable-gpu",
            "--window-size=1600,1000",
            "--no-first-run",
            "--no-default-browser-check",
            "--hide-crash-restore-bubble",
            "--disable-session-crashed-bubble",
            "--noerrdialogs",
            "--disable-extensions",
            "--lang=zh-CN",
            "about:blank",
        ],
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
        creationflags=creationflags,
    )

    ws = None
    results: dict[str, bytes] = {}
    local_opener = urllib.request.build_opener(urllib.request.ProxyHandler({}))
    try:
        ws_url = None
        for _ in range(50):
            try:
                with local_opener.open(f"http://127.0.0.1:{port}/json", timeout=2) as resp:
                    tabs = json.loads(resp.read().decode("utf-8"))
                for t in tabs:
                    if t.get("type") == "page" and "webSocketDebuggerUrl" in t:
                        ws_url = t["webSocketDebuggerUrl"]
                        break
                if ws_url:
                    break
            except Exception:
                time.sleep(0.25)

        if not ws_url:
            raise RuntimeError("后台浏览器启动超时，未能连接到调试接口。")

        ws = websocket.create_connection(ws_url, timeout=40)
        msg_id = [0]

        def cdp(method: str, params: Optional[dict] = None) -> dict:
            msg_id[0] += 1
            cid = msg_id[0]
            ws.send(json.dumps({"id": cid, "method": method, "params": params or {}}))
            while True:
                raw_msg = ws.recv()
                data = json.loads(raw_msg)
                if data.get("id") == cid:
                    if "error" in data:
                        raise RuntimeError(f"浏览器指令失败({method}): {data['error']}")
                    return data.get("result", {})

        cdp("Page.enable")
        cdp("Runtime.enable")
        cdp(
            "Emulation.setDeviceMetricsOverride",
            {"width": 1600, "height": 1000, "deviceScaleFactor": 2, "mobile": False},
        )

        for city in WEATHER_CITIES:
            cname = city["name"]
            url = build_msn_weather_url(cname, city["lon"], city["lat"])
            emit(f"正在打开 MSN 天气页面：{cname} ...")
            cdp("Page.navigate", {"url": url})

            # 等待“健康和安全”与“户外运动”渲染完成
            loaded = False
            for _ in range(40):
                val = (
                    cdp(
                        "Runtime.evaluate",
                        {
                            "expression": (
                                '(() => {'
                                'const t = document.body ? document.body.innerText : "";'
                                'return t.includes("健康和安全") && t.includes("户外运动");'
                                '})()'
                            ),
                            "returnByValue": True,
                        },
                    )
                    .get("result", {})
                    .get("value")
                )
                if val:
                    loaded = True
                    break
                time.sleep(0.6)

            if not loaded:
                raise RuntimeError(f"{cname} 天气页面加载超时，请检查网络连接。")

            time.sleep(1.0)

            # 自动关闭隐私/Cookie弹窗（若有）
            dismissed = (
                cdp(
                    "Runtime.evaluate",
                    {
                        "expression": """
                        (() => {
                            const btns = Array.from(document.querySelectorAll("button, a"));
                            for (const b of btns) {
                                const txt = (b.innerText || "").trim();
                                if (txt === "我接受" || txt === "全部接受" || txt === "Accept") {
                                    b.click();
                                    return txt;
                                }
                            }
                            return null;
                        })()
                        """,
                        "returnByValue": True,
                    },
                )
                .get("result", {})
                .get("value")
            )
            if dismissed:
                time.sleep(0.9)

            # 点击左侧第二个指标“户外运动”
            emit(f"正在切换 {cname} 至【户外运动】并等待图表加载...")
            clicked = (
                cdp(
                    "Runtime.evaluate",
                    {
                        "expression": """
                        (() => {
                            const all = Array.from(document.querySelectorAll("button, div, span, a, li"));
                            for (const el of all) {
                                const txt = (el.innerText || "").trim();
                                if (txt.startsWith("户外运动") && txt.length < 30) {
                                    const r = el.getBoundingClientRect();
                                    if (r.width > 60 && r.height > 20 && r.left < 600) {
                                        el.click();
                                        return true;
                                    }
                                }
                            }
                            return false;
                        })()
                        """,
                        "returnByValue": True,
                    },
                )
                .get("result", {})
                .get("value")
            )
            if not clicked:
                raise RuntimeError(f"未能在 {cname} 页面上找到【户外运动】选项。")

            # 等待“户外运动指数”详图加载完成
            for _ in range(15):
                has_detail = (
                    cdp(
                        "Runtime.evaluate",
                        {
                            "expression": 'document.body && document.body.innerText.includes("户外运动指数")',
                            "returnByValue": True,
                        },
                    )
                    .get("result", {})
                    .get("value")
                )
                if has_detail:
                    break
                time.sleep(0.4)
            time.sleep(1.5)

            # 精确测量位置栏与“健康和安全”大卡片区域
            geom = (
                cdp(
                    "Runtime.evaluate",
                    {
                        "expression": """
                        (() => {
                            let loc = null, card = null;
                            for (const el of document.querySelectorAll("*")) {
                                const t = (el.innerText || "").trim();
                                const r = el.getBoundingClientRect();
                                if (r.width < 10 || r.height < 10) continue;
                                if (t.includes("凉山彝族自治州") && t.length < 40 && r.height < 60 && r.top > 50 && r.top < 300) {
                                    if (!loc || r.width < loc.w) {
                                        loc = {x: r.left, y: r.top, w: r.width, h: r.height};
                                    }
                                }
                                if (t.includes("健康和安全") && t.includes("户外运动指数") && t.includes("中暑") && r.width > 600 && r.height > 300) {
                                    if (!card || r.width * r.height < card.w * card.h) {
                                        card = {x: r.left, y: r.top, w: r.width, h: r.height};
                                    }
                                }
                            }
                            return {loc, card};
                        })()
                        """,
                        "returnByValue": True,
                    },
                )
                .get("result", {})
                .get("value")
                or {}
            )

            loc = geom.get("loc")
            card = geom.get("card")
            if loc and card:
                x1 = max(0.0, card["x"] - 4.0)
                y1 = max(0.0, loc["y"] - 8.0)
                w = card["w"] + 8.0
                # 确保底部不裁掉卡片，同时严格保持目标宽高比
                min_h = (card["y"] + card["h"] + 6.0) - y1
                h = w / target_ratio
                if h < min_h:
                    h = min_h
                    w = h * target_ratio
            else:
                # 兜底固定坐标（1600px 视口实测值）
                x1, y1, w = 171.0, 171.0, 933.0
                h = w / target_ratio

            shot = cdp(
                "Page.captureScreenshot",
                {
                    "format": "png",
                    "clip": {
                        "x": round(x1, 2),
                        "y": round(y1, 2),
                        "width": round(w, 2),
                        "height": round(h, 2),
                        "scale": 2,
                    },
                },
            )
            png_bytes = base64.b64decode(shot["data"])

            # 二次核验并压缩为适中高清尺寸（宽 1400px，保持 Word 清晰度与体积平衡）
            im = Image.open(io.BytesIO(png_bytes))
            if im.width > 1400:
                new_h = max(1, round(1400 / target_ratio))
                im = im.resize((1400, new_h), Image.Resampling.LANCZOS)
                buf = io.BytesIO()
                im.save(buf, format="PNG", optimize=True)
                png_bytes = buf.getvalue()

            results[cname] = png_bytes
            emit(f"已截取 {cname} 天气图（{im.width}×{im.height}px，比例 {im.width/im.height:.3f}）")

        return results
    finally:
        if ws is not None:
            try:
                ws.close()
            except Exception:
                pass
        try:
            proc.terminate()
            proc.wait(timeout=3)
        except Exception:
            try:
                proc.kill()
            except Exception:
                pass
        shutil.rmtree(user_dir, ignore_errors=True)
