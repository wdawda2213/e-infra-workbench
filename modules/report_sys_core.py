# -*- coding: utf-8 -*-
"""
日报系统（RuoYi-Vue）纯后端接口审批引擎
=====================================
目标系统：http://YOUR_REPORT_SYS_HOST:PORT （/prod-api）
核心能力：
  1. 纯 HTTP REST API（零浏览器、毫秒级），支持图形验证码手动登录与 JWT Token 复用；
  2. 实时拉取标段列表（/base/section/list），支持手动选择标段；
  3. 一键生成并导入标准核对模板 Excel（标段、班组长姓名、作业票号、作业点、作业计划），
     同时兼容《明日施工计划》表格；
  4. 自动拉取待审核日报列表与详情，核对班组长、作业票号、作业点、作业计划；
  5. 自动填入审核人与审核日期，纯接口批量/逐条通过或驳回（/daily/report/approve），并输出 Excel 核对台账。
"""
import base64
import csv
import datetime
import json
import re
import time
import urllib.error
import urllib.parse
import urllib.request
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass
from difflib import SequenceMatcher
from pathlib import Path
from typing import Callable, Optional

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from cryptography.hazmat.primitives import serialization
from cryptography.hazmat.primitives.asymmetric import padding

from plan_matcher import extract_procedure_clusters, extract_towers, fuzzy_match_procedure


def _clean_spaces(s: str) -> str:
    """去除所有半角/全角空格、制表符与换行，提升模板宽容度。"""
    return re.sub(r"[\s\u3000\u00a0]+", "", str(s or ""))


def _split_leaders(raw: str) -> list:
    cleaned = str(raw or "").strip()
    out = []
    for p in re.split(r"[,，、/;\n\r]+", cleaned):
        # 剥离括号备注、手机号/数字、所有空白（如 "倪建华13183741191" -> "倪建华"）
        s = re.sub(r"[（(][^）)]*[）)]", "", p)
        s = re.sub(r"\d+", "", s)
        s = _clean_spaces(s)
        if s and s not in out:
            out.append(s)
    return out or [""]


# 风险等级汉字/数字映射（严格精确比对用）
_RISK_CN_MAP = {
    "无": 0, "无风险": 0, "0": 0, "零": 0,
    "一": 1, "1": 1, "Ⅰ": 1, "I": 1,
    "二": 2, "2": 2, "Ⅱ": 2, "II": 2,
    "三": 3, "3": 3, "Ⅲ": 3, "III": 3,
    "四": 4, "4": 4, "Ⅳ": 4, "IV": 4,
    "五": 5, "5": 5, "Ⅴ": 5, "V": 5,
}


def parse_risk_level(val) -> Optional[int]:
    """将各种写法的风险等级（4 / 4级 / 4级风险 / 四级 / 无风险 / 带空格）规范为 0~5 整数；空值返回 None。"""
    s = _clean_spaces(val).upper()
    if not s:
        return None
    if s in _RISK_CN_MAP:
        return _RISK_CN_MAP[s]
    s_trim = re.sub(r"(级风险|级|风险)$", "", s)
    if s_trim in _RISK_CN_MAP:
        return _RISK_CN_MAP[s_trim]
    m = re.search(r"([0-5])", s)
    if m:
        return int(m.group(1))
    return None


def format_risk_level(lv: Optional[int], raw="") -> str:
    if lv is None:
        return str(raw or "").strip() or "未填"
    return "无风险" if lv == 0 else f"{lv}级"


# 扩展输电工程常见工序互斥词库（补充 12 类底数外的接地/组塔/架线/养护等，防止不同工序误判通过）
_EXTRA_PROC_CLUSTERS = {
    "grounding": ("接地", "接地敷设", "接地开挖", "接地体", "接地极", "接地槽", "焊接回填", "开掘敷设"),
    "tower_erect": ("铁塔组立", "组塔", "抱杆", "吊车组塔", "铁塔吊装", "立塔"),
    "stringing": ("导地线", "展放", "张力架线", "紧线", "附件安装", "放线", "牵张"),
    "curing": ("基础养护", "养护", "拆模", "回填土", "余土清理", "基面整修"),
    "clearing": ("砍青", "清障", "通道清理", "林木砍伐", "修路", "道路修筑", "便道"),
}


def _all_proc_clusters(text: str) -> set:
    t = _clean_spaces(text)
    if not t:
        return set()
    c = set(extract_procedure_clusters(t) or set())
    for k, kws in _EXTRA_PROC_CLUSTERS.items():
        if any(kw in t for kw in kws):
            c.add(k)
    return c


_STATUS_LABEL_MAP = {
    0: "草稿箱",
    1: "施工审核中",
    2: "监理审核中(施工已批)",
    10: "终审已通过",
    -1: "施工驳回",
    -2: "监理驳回",
    -10: "已驳回",
}

DEFAULT_BASE_URL = "http://YOUR_REPORT_SYS_HOST:PORT"
API_PREFIX = "/prod-api"

# 平台前端 JSEncrypt 使用的 512-bit RSA 公钥
_RSA_PUB_B64 = (
    "MFwwDQYJKoZIhvcNAQEBBQADSwAwSAJBAL25cglb0dIuUrObcDCnHQGCXE7URTYr"
    "HAYwJt3swEceXq9D30BGB8s3NMeYVMEEi4aPpq1znF7apNC/NiWV9zcCAwEAAQ=="
)


def encrypt_password_rsa(plain: str) -> str:
    """使用平台 RSA 公钥（PKCS1v15）加密登录密码，与前端 JSEncrypt 100% 等价。"""
    pem = (
        "-----BEGIN PUBLIC KEY-----\n"
        + _RSA_PUB_B64
        + "\n-----END PUBLIC KEY-----\n"
    ).encode("ascii")
    pub = serialization.load_pem_public_key(pem)
    cipher = pub.encrypt(plain.encode("utf-8"), padding.PKCS1v15())
    return base64.b64encode(cipher).decode("ascii")


def _norm_base_url(url: str) -> str:
    u = str(url or DEFAULT_BASE_URL).strip()
    if not u:
        u = DEFAULT_BASE_URL
    if not u.startswith(("http://", "https://")):
        u = "http://" + u
    p = urllib.parse.urlparse(u)
    return f"{p.scheme}://{p.netloc}"


class ReportSysClient:
    """日报系统纯 HTTP REST API 客户端。"""

    def __init__(self, base_url: str = DEFAULT_BASE_URL, token: str = ""):
        self.base_url = _norm_base_url(base_url)
        self.token = str(token or "").strip()
        self._opener = urllib.request.build_opener(urllib.request.ProxyHandler({}))

    def _request(self, method: str, path: str, params: dict = None, body: dict = None, need_auth: bool = True, timeout: int = 20) -> dict:
        url = self.base_url + API_PREFIX + path
        if params:
            q = {k: v for k, v in params.items() if v is not None and v != ""}
            if q:
                url += ("&" if "?" in url else "?") + urllib.parse.urlencode(q, doseq=True)
        headers = {
            "Accept": "application/json, text/plain, */*",
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
        }
        if need_auth and self.token:
            headers["Authorization"] = f"Bearer {self.token}"
        data = None
        if body is not None:
            data = json.dumps(body, ensure_ascii=False).encode("utf-8")
            headers["Content-Type"] = "application/json;charset=UTF-8"

        req_method = method.upper()
        max_attempts = 3 if req_method == "GET" else 1
        raw = ""
        for attempt in range(max_attempts):
            req = urllib.request.Request(url, data=data, headers=headers, method=req_method)
            try:
                with self._opener.open(req, timeout=timeout) as resp:
                    raw = resp.read().decode("utf-8", errors="ignore")
                break
            except urllib.error.HTTPError as e:
                err_body = ""
                try:
                    err_body = e.read().decode("utf-8", errors="ignore")[:240]
                except Exception:
                    pass
                if attempt < max_attempts - 1 and e.code in (429, 500, 502, 503, 504):
                    time.sleep(0.5 * (2 ** attempt))
                    continue
                raise RuntimeError(f"日报系统 HTTP {e.code}: {err_body or e.reason}") from e
            except Exception as e:
                if attempt < max_attempts - 1:
                    time.sleep(0.5 * (2 ** attempt))
                    continue
                raise RuntimeError(f"无法连接日报系统（{self.base_url}）：{e}") from e

        try:
            j = json.loads(raw)
        except Exception as e:
            raise RuntimeError(f"日报系统返回非 JSON 内容：{raw[:160]}") from e

        code = j.get("code")
        if code == 401:
            self.token = ""
            raise PermissionError(j.get("msg") or "登录已过期，请重新输入验证码登录日报系统。")
        if code is not None and int(code) != 200:
            raise RuntimeError(j.get("msg") or f"接口返回错误码 {code}")
        return j

    def fetch_captcha(self) -> dict:
        j = self._request("GET", "/captchaImage", need_auth=False, timeout=12)
        enabled = j.get("captchaEnabled", True)
        img_b64 = j.get("img") or ""
        return {
            "captchaEnabled": bool(enabled),
            "uuid": j.get("uuid") or "",
            "img": ("data:image/jpeg;base64," + img_b64) if img_b64 else "",
        }

    def login(self, username: str, password: str, code: str = "", uuid: str = "") -> dict:
        payload = {
            "username": str(username or "").strip(),
            "password": encrypt_password_rsa(str(password or "")),
            "code": str(code or "").strip(),
            "uuid": str(uuid or "").strip(),
        }
        j = self._request("POST", "/login", body=payload, need_auth=False, timeout=15)
        tok = j.get("token") or (j.get("data") or {}).get("token") or ""
        if not tok:
            raise RuntimeError(j.get("msg") or "登录未返回 Token")
        self.token = str(tok)
        info = self.get_info()
        return {"token": self.token, "user": info}

    def get_info(self) -> dict:
        if not self.token:
            raise PermissionError("尚未登录日报系统")
        j = self._request("GET", "/getInfo", need_auth=True, timeout=12)
        user = j.get("user") or {}
        return {
            "userId": user.get("userId"),
            "userName": user.get("userName") or "",
            "nickName": user.get("nickName") or "",
            "roles": j.get("roles") or [],
        }

    def _list_all_pages(
        self,
        path: str,
        base_params: Optional[dict] = None,
        page_size: int = 200,
        timeout: int = 25,
        max_pages: int = 100,
    ) -> list:
        """按页码遍历分页列表接口，直到取完 total 或遇到空页/末页。"""
        all_rows = []
        seen_ids = set()
        page_num = 1
        while page_num <= max_pages:
            params = dict(base_params or {})
            params["pageNum"] = page_num
            params["pageSize"] = page_size
            j = self._request("GET", path, params=params, need_auth=True, timeout=timeout)
            rows = j.get("rows") or j.get("data") or []
            if not isinstance(rows, list) or not rows:
                break
            added = 0
            for r in rows:
                if isinstance(r, dict):
                    rid = r.get("id") if r.get("id") is not None else r.get("sectionId")
                    if rid is not None:
                        if rid in seen_ids:
                            continue
                        seen_ids.add(rid)
                all_rows.append(r)
                added += 1
            total = j.get("total")
            try:
                total_int = int(total) if total is not None else None
            except Exception:
                total_int = None
            if total_int is not None and len(all_rows) >= total_int:
                break
            if len(rows) < page_size or added == 0:
                break
            page_num += 1
        return all_rows

    def list_sections(self) -> list:
        rows = self._list_all_pages("/base/section/list", page_size=200, timeout=20)
        out = []
        for r in rows:
            if not isinstance(r, dict):
                continue
            sid = r.get("id") if r.get("id") is not None else r.get("sectionId")
            name = r.get("name") or r.get("sectionName") or str(sid or "")
            if sid is not None:
                out.append({
                    "id": str(sid),
                    "name": str(name).strip(),
                    "projectName": str(r.get("projectName") or "").strip(),
                })
        return out

    def list_pending_reports(self, section_id: str = "", job_date: str = "", page_size: int = 200) -> list:
        """拉取待审核日报列表（viewModel=Approve, status=-11 表示全部待审核）。"""
        params = {
            "viewModel": "Approve",
            "status": -11,
        }
        if section_id:
            params["sectionId"] = section_id
        if job_date:
            params["jobDate"] = job_date
        return self._list_all_pages("/daily/report/list", base_params=params, page_size=page_size, timeout=25)

    def list_reviewed_reports(self, section_id: str = "", job_date: str = "", page_size: int = 200) -> list:
        """
        拉取已审批通过的日报列表（用于事后复核纠偏）：
          - status=2 ：监理审核中（施工侧已审批通过）
          - status=10：审核通过（终审已通过）
        """
        return self._list_by_statuses((2, 10), section_id=section_id, job_date=job_date, page_size=page_size)

    def list_effective_reports(
        self,
        section_id: str = "",
        job_date: str = "",
        include_pending: bool = True,
        page_size: int = 200,
    ) -> list:
        """
        拉取当日有效日报列表（用于与易建通实时打卡核对）：
          - include_pending=True : 含施工审核中(1) + 监理审核中(2) + 审核通过(10)
          - include_pending=False: 仅含已审批通过(2, 10)
        """
        statuses = (1, 2, 10) if include_pending else (2, 10)
        return self._list_by_statuses(statuses, section_id=section_id, job_date=job_date, page_size=page_size)

    def _list_by_statuses(self, statuses: tuple, section_id: str = "", job_date: str = "", page_size: int = 200) -> list:
        seen = set()
        out = []
        for st in statuses:
            params = {
                "viewModel": "Query",
                "status": st,
            }
            if section_id:
                params["sectionId"] = section_id
            if job_date:
                params["jobDate"] = job_date
            for row in self._list_all_pages("/daily/report/list", base_params=params, page_size=page_size, timeout=25):
                rid = row.get("id")
                if rid is not None and rid not in seen:
                    seen.add(rid)
                    out.append(row)
        return out

    def get_report_detail(self, report_id) -> dict:
        j = self._request("GET", f"/daily/report/{report_id}", need_auth=True, timeout=20)
        return j.get("data") or {}

    def approve_reports(
        self,
        ids: list,
        approve_user: str,
        approve_pass: int = 1,
        approve_comments: str = "",
        approve_date: str = "",
    ) -> dict:
        if not ids:
            raise ValueError("待审核记录 ID 列表不能为空")
        if not str(approve_user or "").strip():
            raise ValueError("审核人姓名不能为空")
        if int(approve_pass) == 0 and not str(approve_comments or "").strip():
            raise ValueError("驳回时必须填写审核意见")
        dt_str = str(approve_date or "").strip() or time.strftime("%Y-%m-%d %H:%M:%S")
        payload = {
            "ids": list(ids),
            "approveUser": str(approve_user).strip(),
            "approveDate": dt_str,
            "approveComments": str(approve_comments).strip() if str(approve_comments or "").strip() else None,
            "approvePass": int(approve_pass),
        }
        return self._request("POST", "/daily/report/approve", body=payload, need_auth=True, timeout=25)


# ── 标准核对模板生成 & 表格解析 ─────────────────────────────────────────────

TEMPLATE_HEADERS = [
    "标段（选填）",
    "班组长姓名",
    "作业票号",
    "作业点（塔号）",
    "作业计划（施工内容）",
    "风险等级（选填）",
    "备注",
]


def generate_verify_template(out_path) -> Path:
    """一键生成标准《日报系统审核核对模板.xlsx》，含说明与示例行。"""
    p = Path(out_path)
    p.parent.mkdir(parents=True, exist_ok=True)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "日报核对清单"

    ws.merge_cells("A1:G1")
    ws["A1"] = "日报系统接口审批核对模板（说明：标段/作业票号/风险等级可留空；作业点多个塔号用顿号或逗号隔开）"
    ws["A1"].font = Font(name="微软雅黑", size=10, bold=True, color="1D4ED8")
    ws["A1"].fill = PatternFill("solid", fgColor="EFF6FF")
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 24

    hdr_fill = PatternFill("solid", fgColor="1E3A5F")
    hdr_font = Font(name="微软雅黑", size=10, bold=True, color="FFFFFF")
    thin = Side(style="thin", color="D1D5DB")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for col_idx, text in enumerate(TEMPLATE_HEADERS, 1):
        c = ws.cell(row=2, column=col_idx, value=text)
        c.fill = hdr_fill
        c.font = hdr_font
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border
    ws.row_dimensions[2].height = 24

    samples = [
        ["示例标段1", "张某某", "SZ-A4-XXXXXXXXXXXX-0001", "5L001、5L002、5L003", "5L001-5L003接地敷设", "4级", "示例行1（填写前可删除）"],
        ["示例标段2", "李某某", "SZ-B3-XXXXXXXXXXXX-0002", "2L048", "2L048人工挖孔开挖、工地运输", "3级", "示例行2（票号可只填后半段如0405-0722）"],
    ]
    body_font = Font(name="微软雅黑", size=10)
    for r_idx, row_vals in enumerate(samples, 3):
        for c_idx, val in enumerate(row_vals, 1):
            c = ws.cell(row=r_idx, column=c_idx, value=val)
            c.font = body_font
            c.border = border
            c.alignment = Alignment(vertical="center", wrap_text=True)
        ws.row_dimensions[r_idx].height = 22

    widths = [14, 14, 30, 26, 38, 16, 28]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w

    wb.save(p)
    return p


def _norm_ticket(t: str) -> str:
    """去除所有半角/全角空格并统一连字符，但保留全部字母数字（绝不模糊篡改）。"""
    s = _clean_spaces(t).upper()
    s = re.sub(r"[－—–_]", "-", s)
    return s


def _tickets_match(sys_ticket: str, plan_ticket: str) -> bool:
    """
    作业票号绝对严格核对：
      - 模板留空：不拦截（放行）；
      - 模板非空：去除多余空格后必须与系统票号完全一致，或当模板填写尾部简写（如 0405-0722）时，
        系统票号必须精确以 `-{plan_ticket}` 结尾（或完全相等），不允许差任何一个字符！
    """
    st = _norm_ticket(sys_ticket)
    pt = _norm_ticket(plan_ticket)
    if not pt:
        return True
    if not st:
        return False
    if st == pt:
        return True
    # 仅允许尾部完整段简写（如 0405-0722 匹配 SZ-B3-1119332400010405-0722）
    if len(pt) >= 6 and (st.endswith("-" + pt) or st.endswith(pt) and "-" in pt):
        return True
    return False


def _norm_section(s: str) -> str:
    return _clean_spaces(s)


def _extract_work_points(detail: dict) -> list:
    pts = []
    for wp in (detail.get("workPointList") or []):
        if isinstance(wp, dict):
            name = _clean_spaces(wp.get("workPointName") or wp.get("name") or "")
            if name:
                pts.append(name)
        elif isinstance(wp, str) and _clean_spaces(wp):
            pts.append(_clean_spaces(wp))
    if not pts and detail.get("pointNames"):
        pts = [_clean_spaces(x) for x in str(detail.get("pointNames")).split(",") if _clean_spaces(x)]
    return pts


def _extract_leader_candidates(detail: dict) -> list:
    """从日报详情提取班组长/工作负责人候选姓名列表（精准识别 FBGW0 工作负责人 + sgTeam）。"""
    cands = []
    # 1. 从人员列表精准找工作负责人（日报系统岗位码 FBGW0 = 工作负责人）
    for u in (detail.get("users") or []):
        if not isinstance(u, dict):
            continue
        name = _clean_spaces(u.get("name") or "")
        post = str(u.get("post") or "").strip().upper()
        if name and (post in ("FBGW0", "0900101", "工作负责人", "班组负责人") or "负责人" in post or "班长" in post):
            if name not in cands:
                cands.append(name)
    # 2. 从施工班组名称提取姓名（如 "基础郑中班组" -> "郑中"，"沙马史布班组" -> "沙马史布"）
    sg = _clean_spaces(detail.get("sgTeam") or "")
    if sg:
        cleaned = re.sub(r"^(线路基础|索道施工|基础|索道|铁塔|架线|施工|线路|材料|运输)[-—_]*", "", sg)
        cleaned = re.sub(r"(基础|索道|铁塔|架线|施工|线路|材料|运输|班组|班|\d+班).*$", "", cleaned)
        cleaned = re.sub(r"^.*?[-—_]", "", cleaned).strip()
        if 2 <= len(cleaned) <= 5 and cleaned not in cands:
            cands.append(cleaned)
    # 3. 兜底：若仍为空，取人员列表中第 1 位骨干
    if not cands:
        for u in (detail.get("users") or []):
            if isinstance(u, dict) and u.get("backbone"):
                n0 = _clean_spaces(u.get("name") or "")
                if n0 and n0 not in cands:
                    cands.append(n0)
                    break
    return cands


def _extract_points_set(raw_list_or_str) -> set:
    if isinstance(raw_list_or_str, (list, tuple, set)):
        joined = "、".join(_clean_spaces(x) for x in raw_list_or_str if _clean_spaces(x))
    else:
        joined = str(raw_list_or_str or "")
    # 兼容塔号间多余空格（如 "5L 001"）及全角连字符 "–"/"—"
    norm_joined = re.sub(r"([1-9][LR])\s+(\d{3})", r"\1\2", joined, flags=re.I)
    norm_joined = re.sub(r"[–—－]", "-", norm_joined)
    # 直接提取全部显式塔号（保证跨侧如 2L046-2R046 两个端点都完整收录）
    explicit = {m.upper() for m in re.findall(r"[1-9][LR]\d{3}", norm_joined, flags=re.I)}
    towers = set(extract_towers(norm_joined) or set()) | explicit
    if towers:
        return towers
    toks = [_clean_spaces(x).upper() for x in re.split(r"[、,，;；/\s]+", norm_joined) if _clean_spaces(x)]
    return set(toks)


def _content_matches(sys_content: str, plan_content: str) -> tuple:
    """
    对比日报作业计划与表格作业计划（工序表述有宽容度，但不同工序绝不能填错！）：
      1. 忽略多余空格、全角空格、标点、塔号前缀；
      2. 优先提取工序簇（12类底数 + 接地/组塔/架线/养护/清障）：
         - 若两边均识别出工序簇且交集为空 -> 立即判为工序不符，绝不走相似度兜底！
         - 若交集非空 -> 放行（允许同工序不同口语化表述，如「人工挖孔」≈「挖孔基础人工开挖」）。
      3. 若均未命中已知工序词库，再做去空白/去塔号包含匹配与高阈值（>=0.60）相似度兜底。
    """
    sc = str(sys_content or "").strip()
    pc = str(plan_content or "").strip()
    if not _clean_spaces(pc):
        return True, "表格未填作业计划"
    if not _clean_spaces(sc):
        return False, "系统作业计划为空"

    strip_tower = lambda s: re.sub(r"[1-9][LR]\s*\d{3}(?:\s*[-~至]\s*[1-9][LR]\s*\d{3})?", "", s, flags=re.I)
    sc_body = re.sub(r"[\s\u3000\-—–~、,，;；:：#()（）]+", "", strip_tower(sc))
    pc_body = re.sub(r"[\s\u3000\-—–~、,，;；:：#()（）]+", "", strip_tower(pc))

    # 1. 工序簇互斥优先校验（防止不同工序填错被误放行）
    sys_clusters = _all_proc_clusters(sc_body or sc)
    plan_clusters = _all_proc_clusters(pc_body or pc)
    if sys_clusters and plan_clusters:
        overlap = sys_clusters & plan_clusters
        if overlap:
            return True, f"工序一致（{pc[:24]}）"
        return False, f"工序填错（系统：{sc[:28]} / 表格：{pc[:28]}）"

    # 2. 去塔号去空格后的精确/包含匹配
    if pc_body and sc_body and (pc_body in sc_body or sc_body in pc_body):
        return True, f"作业计划一致（{pc[:24]}）"

    # 3. 12 类底数工序模糊引擎
    ok, note = fuzzy_match_procedure(sc, pc)
    if ok:
        return True, note

    # 4. 仅在双方均无明确工序分类时使用较严格相似度（>=0.60）兜底
    if not sys_clusters and not plan_clusters:
        ratio = SequenceMatcher(None, sc_body or _clean_spaces(sc), pc_body or _clean_spaces(pc)).ratio()
        if ratio >= 0.60:
            return True, f"作业计划匹配（相似度 {int(ratio * 100)}%）"
    return False, f"作业计划不符（系统：{sc[:28]} / 表格：{pc[:28]}）"


def load_verify_table(table_path) -> dict:
    """
    解析核对表格（支持标准《日报核对模板》及《明日施工计划》.xlsx / .csv）。
    返回 {"rows": [...], "by_leader": {leader: [row, ...]}, "has_ticket_col": bool}
    """
    p = Path(table_path)
    if not p.exists():
        raise FileNotFoundError(f"核对表格不存在：{p}")

    raw_rows = []
    if p.suffix.lower() == ".csv":
        with open(p, "r", encoding="utf-8-sig", newline="") as f:
            raw_rows = [list(r) for r in csv.reader(f)]
    else:
        wb = openpyxl.load_workbook(p, data_only=True)
        # 优先选包含“日报核对”或“明日”的 sheet，否则遍历全部 sheet 找表头
        chosen_ws = wb.active
        for name in wb.sheetnames:
            if any(k in name for k in ("核对", "日报", "计划")):
                chosen_ws = wb[name]
                break
        for row in chosen_ws.iter_rows(values_only=True):
            raw_rows.append(["" if v is None else str(v).strip() for v in row])

    # 定位表头行（要求至少 2 个独立单元格命中表头关键字，避免把顶部合并说明行误判为表头）
    hdr_idx = -1
    col_map = {}
    for i, r in enumerate(raw_rows[:15]):
        cand_map = {}
        for j, cell in enumerate(r):
            c = str(cell or "").strip()
            if not c or len(c) > 24:
                continue
            if any(k in c for k in ("班组长", "负责人")) and "leader" not in cand_map:
                cand_map["leader"] = j
            elif any(k in c for k in ("作业票", "票号")) and "ticket" not in cand_map:
                cand_map["ticket"] = j
            elif any(k in c for k in ("作业点", "塔号", "桩号", "作业部位")) and "point" not in cand_map:
                cand_map["point"] = j
            elif any(k in c for k in ("作业计划", "施工内容", "工作内容", "工序")) and "plan" not in cand_map:
                cand_map["plan"] = j
            elif "标段" in c and "section" not in cand_map:
                cand_map["section"] = j
            elif "风险" in c and "risk" not in cand_map:
                cand_map["risk"] = j
        if len(cand_map) >= 2 and any(k in cand_map for k in ("leader", "ticket", "point")):
            hdr_idx = i
            col_map = cand_map
            break

    if hdr_idx < 0:
        raise ValueError("未能识别核对表格的表头，请点击「下载核对模板」使用标准表头（班组长姓名、作业票号、作业点、作业计划）。")

    rows = []
    by_leader = {}
    empty_streak = 0
    for r in raw_rows[hdr_idx + 1:]:
        get = lambda k: (r[col_map[k]].strip() if (k in col_map and col_map[k] < len(r)) else "")
        leader_raw = get("leader")
        ticket = get("ticket")
        point = get("point")
        plan = get("plan")
        section = get("section")
        if not any((leader_raw, ticket, point, plan)):
            empty_streak += 1
            if empty_streak >= 3 and rows:
                break
            continue
        empty_streak = 0
        # 过滤说明/汇总行
        if any(k in leader_raw for k in ("合计", "总计", "说明", "制表")):
            continue

        leaders = _split_leaders(leader_raw) if leader_raw else [""]
        risk_raw = get("risk")
        rec = {
            "section": _clean_spaces(section),
            "leader_raw": _clean_spaces(leader_raw),
            "leaders": leaders,
            "ticket": _norm_ticket(ticket),
            "point_raw": point.strip(),
            "points": _extract_points_set(point),
            "plan": plan.strip(),
            "risk_raw": risk_raw.strip(),
            "risk_level": parse_risk_level(risk_raw),
        }
        rows.append(rec)
        for ld in leaders:
            if ld:
                by_leader.setdefault(ld, []).append(rec)

    if not rows:
        raise ValueError("核对表格中未解析到任何有效计划行，请检查表格内容。")

    return {
        "rows": rows,
        "by_leader": by_leader,
        "has_ticket_col": "ticket" in col_map,
    }


@dataclass
class ReportRuleConfig:
    check_leader: bool = True
    check_ticket: bool = True
    check_risk: bool = True
    check_point: bool = True
    check_plan: bool = True
    link_ejijian: bool = True   # 联动 e基建 2.0 三方作业票号核验（表格 = e基建 = 日报）
    fail_action: str = "skip"   # "skip" | "reject"


def _find_ejijian_ticket(ticket: str, ej_tickets: set) -> str:
    """在 e基建权威票号集合中严格查找匹配票号（精确相等或尾部完整段匹配），返回命中的 e基建票号或空串。"""
    t = _norm_ticket(ticket)
    if not t or not ej_tickets:
        return ""
    if t in ej_tickets:
        return t
    for ej_t in ej_tickets:
        if _tickets_match(ej_t, t):
            return ej_t
    return ""


def evaluate_daily_report(detail: dict, table_data: dict, cfg: ReportRuleConfig, ejijian_data: dict = None) -> dict:
    """对单条日报详情执行核对，返回核对结果与通过/拦截原因（支持联动 e基建三方票号核验）。"""
    rid = detail.get("id")
    job_date = str(detail.get("jobDate") or "").strip()
    section_name = str(detail.get("sectionName") or "").strip()
    sg_team = str(detail.get("sgTeam") or "").strip()
    report_code = _norm_ticket(detail.get("reportCode") or "")
    work_points = _extract_work_points(detail)
    sys_pts = _extract_points_set(work_points)
    content = str(detail.get("content") or "").strip()
    raw_risk = detail.get("riskLevel")
    sys_risk = parse_risk_level(raw_risk)
    status_val = detail.get("status")
    try:
        status_int = int(status_val) if status_val is not None else None
    except Exception:
        status_int = None
    status_label = _STATUS_LABEL_MAP.get(status_int, str(status_val or ""))
    leaders = _extract_leader_candidates(detail)
    leader_disp = leaders[0] if leaders else sg_team

    use_ej = bool(cfg.link_ejijian and ejijian_data is not None)
    ej_tickets = (ejijian_data or {}).get("tickets") or set()
    ej_by_leader = (ejijian_data or {}).get("by_leader") or {}
    ej_hit_sys = _find_ejijian_ticket(report_code, ej_tickets) if use_ej else ""
    leader_ej_tks = []
    if use_ej:
        for ld in leaders:
            if ld in ej_by_leader:
                leader_ej_tks = ej_by_leader[ld]
                break

    all_rows = table_data["rows"]
    by_leader = table_data["by_leader"]

    # 1. 查找候选计划行：优先按班组长命中；其次按作业票号精确命中
    cand_rows = []
    matched_leader = ""
    for ld in leaders:
        if ld in by_leader:
            cand_rows.extend(by_leader[ld])
            matched_leader = ld
            break
    if not cand_rows and sg_team:
        sg_clean = _clean_spaces(sg_team)
        for ld, rlist in by_leader.items():
            if ld and ld in sg_clean:
                cand_rows.extend(rlist)
                matched_leader = ld
                break
    if not cand_rows and report_code:
        for r in all_rows:
            if r["ticket"] and _tickets_match(report_code, r["ticket"]):
                cand_rows.append(r)

    reasons = []
    if not cand_rows:
        if cfg.check_leader:
            reasons.append(f"班组长「{leader_disp or '未知'}」不在核对表格中")
        else:
            cand_rows = all_rows

    # 2. 在候选行中找最佳匹配行（票号与风险等级绝对严格，联动时要求三方票号全部一致）
    best_pass = False
    best_notes = []
    best_reasons = list(reasons)
    best_ej_matched = None if not use_ej else False
    best_ej_disp = ej_hit_sys or ("、".join(leader_ej_tks) if leader_ej_tks else ("未查到" if use_ej else ""))

    if cand_rows and not reasons:
        best_score = -1
        for row in cand_rows:
            r_notes = []
            r_errs = []
            score = 0
            r_ej_ok = None

            if matched_leader:
                r_notes.append(f"班组长:{matched_leader}")
                score += 10

            # 作业票号核对（支持三方联动：表格 == e基建 == 日报系统）
            if use_ej:
                pt = row.get("ticket") or ""
                ej_hit_plan = _find_ejijian_ticket(pt, ej_tickets) if pt else ""
                if not pt:
                    r_ej_ok = False
                    r_errs.append("三方核验失败：表格未填写作业票号")
                elif not report_code:
                    r_ej_ok = False
                    r_errs.append("三方核验失败：日报系统作业票号为空")
                elif _tickets_match(report_code, pt) and ej_hit_sys:
                    r_ej_ok = True
                    r_notes.append("三方票号一致(表格=e基建=日报)")
                    score += 30
                elif _tickets_match(report_code, pt) and not ej_hit_sys:
                    r_ej_ok = False
                    hint = f"；e基建该班组票号:{'、'.join(leader_ej_tks)}" if leader_ej_tks else "；e基建未查到对应票号"
                    r_errs.append(f"三方票号不符：日报与表格均为 {report_code}，但 e基建日计划未命中{hint}")
                elif ej_hit_sys and not _tickets_match(report_code, pt):
                    r_ej_ok = False
                    r_errs.append(f"三方票号不符：日报与e基建均为 {ej_hit_sys}，表格写为 {pt}（表格票号有误）")
                elif ej_hit_plan and not _tickets_match(report_code, pt):
                    r_ej_ok = False
                    r_errs.append(f"三方票号不符：表格与e基建均为 {ej_hit_plan}，日报写为 {report_code}（日报票号有误）")
                else:
                    r_ej_ok = False
                    ej_str = "、".join(leader_ej_tks) if leader_ej_tks else "无"
                    r_errs.append(f"三方票号不符（日报:{report_code} | 表格:{pt} | e基建:{ej_str}）")
            elif cfg.check_ticket and row["ticket"]:
                if _tickets_match(report_code, row["ticket"]):
                    r_notes.append("票号精确一致")
                    score += 25
                else:
                    r_errs.append(f"作业票号错误（系统:{report_code or '空'} ≠ 表格:{row['ticket']}）")

            # 风险等级严格核对（绝对不能填错）
            if cfg.check_risk and row.get("risk_level") is not None:
                if sys_risk == row["risk_level"]:
                    r_notes.append(f"风险等级一致({format_risk_level(sys_risk)})")
                    score += 20
                else:
                    r_errs.append(
                        f"风险等级错误（系统:{format_risk_level(sys_risk, raw_risk)} ≠ 表格:{format_risk_level(row['risk_level'], row.get('risk_raw', ''))}）"
                    )

            # 作业点核对（忽略多余空格，不允许错报/超范围）
            if cfg.check_point and row["points"]:
                if not sys_pts:
                    r_errs.append("系统未填作业点")
                elif sys_pts.issubset(row["points"]) or (sys_pts & row["points"]):
                    extra = sys_pts - row["points"]
                    if extra:
                        r_errs.append(f"作业点超出表格范围（多出:{'、'.join(sorted(extra))}）")
                    else:
                        r_notes.append(f"作业点一致({','.join(sorted(sys_pts))})")
                        score += 25
                else:
                    r_errs.append(f"作业点不符（系统:{'、'.join(work_points) or '空'} / 表格:{row['point_raw']}）")

            # 作业计划核对（同工序表述有宽容度，但不同工序绝不能填错）
            if cfg.check_plan and row["plan"]:
                ok_p, p_note = _content_matches(content, row["plan"])
                if ok_p:
                    r_notes.append(p_note)
                    score += 25
                else:
                    r_errs.append(p_note)

            if not r_errs:
                best_pass = True
                best_notes = r_notes
                best_reasons = []
                best_ej_matched = r_ej_ok
                break
            if score > best_score:
                best_score = score
                best_notes = r_notes
                best_reasons = r_errs
                best_ej_matched = r_ej_ok

    action = "approve" if best_pass else ("reject" if cfg.fail_action == "reject" else "skip")
    return {
        "id": rid,
        "jobDate": job_date,
        "sectionName": section_name,
        "sgTeam": sg_team,
        "leader": leader_disp,
        "reportCode": report_code,
        "ejijianTicket": best_ej_disp,
        "ejijianMatched": best_ej_matched,
        "workPoints": "、".join(work_points),
        "content": content,
        "riskLevel": format_risk_level(sys_risk, raw_risk),
        "statusLabel": status_label,
        "pass": best_pass,
        "action": action,
        "notes": best_notes,
        "reasons": best_reasons,
        "execResult": "",
    }


def export_report_sys_excel(results: list, out_path: Path, is_audit: bool = False) -> Path:
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "已审批复核台账" if is_audit else "日报系统审核台账"
    headers = ["处理结果", "当前状态", "标段", "作业时间", "班组长/班组", "日报作业票号", "e基建作业票号", "风险等级", "作业点", "作业计划", "核对依据 / 不符原因"]
    hdr_fill = PatternFill("solid", fgColor="1E3A5F")
    hdr_font = Font(name="微软雅黑", size=10, bold=True, color="FFFFFF")
    err_fill = PatternFill("solid", fgColor="FEF2F2")
    ok_fill = PatternFill("solid", fgColor="F0FDF4")
    for i, h in enumerate(headers, 1):
        c = ws.cell(row=1, column=i, value=h)
        c.fill = hdr_fill
        c.font = hdr_font
        c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 24

    for idx, r in enumerate(results, 2):
        det = "；".join(r["notes"]) if r["pass"] else "；".join(r["reasons"])
        vals = [
            r.get("execResult", ""),
            r.get("statusLabel", ""),
            r.get("sectionName", ""),
            r.get("jobDate", ""),
            f"{r.get('leader', '')} / {r.get('sgTeam', '')}",
            r.get("reportCode", ""),
            r.get("ejijianTicket", ""),
            r.get("riskLevel", ""),
            r.get("workPoints", ""),
            r.get("content", ""),
            det,
        ]
        row_fill = ok_fill if r.get("pass") else err_fill
        for c_idx, v in enumerate(vals, 1):
            cell = ws.cell(row=idx, column=c_idx, value=v)
            cell.font = Font(name="微软雅黑", size=10, color=("991B1B" if not r.get("pass") and c_idx in (1, 11) else "111827"))
            cell.fill = row_fill
            cell.alignment = Alignment(vertical="center", wrap_text=True)

    for i, w in enumerate([16, 18, 10, 12, 20, 28, 28, 10, 22, 34, 44], 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
    wb.save(out_path)
    return out_path


def run_report_sys_approval(
    client: ReportSysClient,
    table_path: str,
    rule_cfg: ReportRuleConfig,
    section_id: str = "",
    job_date: str = "",
    approve_user: str = "",
    dry_run: bool = True,
    audit_reviewed: bool = False,
    ejijian_data: dict = None,
    out_dir=None,
    on_progress: Optional[Callable] = None,
) -> dict:
    """
    执行日报系统核对与审批：
      - audit_reviewed=True ：纯只读复核「已审批记录（监理审核中 + 终审已通过）」，异常记录置顶标红；
      - audit_reviewed=False, dry_run=True ：预演核对待审核记录；
      - audit_reviewed=False, dry_run=False：纯接口批量审批待审核记录（自动填审核人与审核日期）。
    """
    on_progress = on_progress or (lambda *a, **k: None)
    on_progress("status", 10, "正在解析日报核对表格…")
    table_data = load_verify_table(table_path)

    if audit_reviewed:
        on_progress("status", 25, "正在拉取已审批日报列表（施工已通过/终审通过）…")
        rows = client.list_reviewed_reports(section_id=section_id, job_date=job_date)
    else:
        on_progress("status", 25, "正在拉取日报系统待审核列表…")
        rows = client.list_pending_reports(section_id=section_id, job_date=job_date)
    total = len(rows)

    details = []
    if rows:
        label_txt = "已审批" if audit_reviewed else "待审核"
        on_progress("status", 40, f"共 {total} 条{label_txt}日报，正在并发拉取详情…")
        detail_map = {}
        with ThreadPoolExecutor(max_workers=8) as ex:
            futs = {ex.submit(client.get_report_detail, r["id"]): r for r in rows if r.get("id") is not None}
            done = 0
            for f in as_completed(futs):
                base_row = futs[f]
                done += 1
                try:
                    d = f.result() or {}
                    merged = dict(base_row)
                    merged.update(d)
                    detail_map[base_row["id"]] = merged
                except Exception:
                    detail_map[base_row["id"]] = base_row
                on_progress("status", 40 + int(30 * done / max(total, 1)), f"正在拉取日报详情 ({done}/{total})…")
        for r in rows:
            if r.get("id") in detail_map:
                details.append(detail_map[r["id"]])

    on_progress("status", 72, "正在逐条核对班组长、三方作业票号、风险等级、作业点与作业计划…" if (rule_cfg.link_ejijian and ejijian_data is not None) else "正在逐条核对班组长、作业票号、风险等级、作业点与作业计划…")
    results = []
    pass_ids = []
    reject_items = []
    for d in details:
        ev = evaluate_daily_report(d, table_data, rule_cfg, ejijian_data=ejijian_data)
        if audit_reviewed:
            ev["execResult"] = "复核正常" if ev["pass"] else "复核异常"
        elif dry_run:
            ev["execResult"] = "预演-拟通过" if ev["pass"] else ("预演-拟驳回" if ev["action"] == "reject" else "预演-跳过")
        results.append(ev)
        if not audit_reviewed:
            if ev["action"] == "approve":
                pass_ids.append(ev["id"])
            elif ev["action"] == "reject":
                reject_items.append(ev)

    # 复核模式：异常记录排在最前，一眼定位问题
    if audit_reviewed:
        results.sort(key=lambda x: (1 if x["pass"] else 0, x.get("sectionName", ""), x.get("leader", "")))

    approved_cnt = 0
    rejected_cnt = 0
    if not audit_reviewed and not dry_run:
        if not str(approve_user or "").strip():
            raise RuntimeError("请先填写「审核人姓名」后再执行真实审批。")
        now_dt = time.strftime("%Y-%m-%d %H:%M:%S")
        if pass_ids:
            on_progress("status", 82, f"正在通过接口批量审核通过 {len(pass_ids)} 条（审核人：{approve_user}）…")
            for i in range(0, len(pass_ids), 20):
                chunk = pass_ids[i : i + 20]
                client.approve_reports(ids=chunk, approve_user=approve_user, approve_pass=1, approve_date=now_dt)
                approved_cnt += len(chunk)
            pass_set = set(pass_ids)
            for ev in results:
                if ev["id"] in pass_set:
                    ev["execResult"] = f"已通过({approve_user})"

        if reject_items and rule_cfg.fail_action == "reject":
            on_progress("status", 90, f"正在通过接口驳回 {len(reject_items)} 条不符记录…")
            for ev in reject_items:
                reason = "；".join(ev["reasons"]) or "与核对计划表不符"
                try:
                    client.approve_reports(
                        ids=[ev["id"]],
                        approve_user=approve_user,
                        approve_pass=0,
                        approve_comments=reason,
                        approve_date=now_dt,
                    )
                    ev["execResult"] = "已接口驳回"
                    rejected_cnt += 1
                except Exception as e:
                    ev["execResult"] = f"驳回失败:{e}"

        for ev in results:
            if not ev.get("execResult"):
                ev["execResult"] = "已跳过不审"

    out_dir = Path(out_dir) if out_dir else (Path.home() / "Desktop" / "日报系统审批台账")
    ts = time.strftime("%Y%m%d_%H%M%S")
    mode_tag = "已审批复核" if audit_reviewed else ("预演核对" if dry_run else "接口审批")
    xlsx_path = export_report_sys_excel(results, out_dir / f"日报系统{mode_tag}台账_{ts}.xlsx", is_audit=audit_reviewed)

    return {
        "dry_run": dry_run,
        "audit_reviewed": audit_reviewed,
        "total": len(results),
        "passed": sum(1 for x in results if x["pass"]),
        "failed": sum(1 for x in results if not x["pass"]),
        "approved": approved_cnt,
        "rejected": rejected_cnt,
        "results": results,
        "xlsx_path": str(xlsx_path),
    }


def fetch_daily_plan_people(
    client: ReportSysClient,
    section_id: str = "",
    job_date: str = "",
    include_pending: bool = True,
    on_progress: Optional[Callable] = None,
) -> dict:
    """
    并发拉取指定日期在日报计划系统内的全部人员（用于与易建通实时打卡对比）。
    返回 {"job_date": str, "report_count": int, "person_count": int, "people_by_name": dict, "reports": list}
    """
    on_progress = on_progress or (lambda *a, **k: None)
    dt = str(job_date or "").strip() or time.strftime("%Y-%m-%d")
    rows = client.list_effective_reports(
        section_id=section_id,
        job_date=dt,
        include_pending=include_pending,
    )
    total = len(rows)
    details = []
    if rows:
        on_progress("status", 20, f"日报系统共 {total} 条计划，正在并发提取人员名单…")
        detail_map = {}
        with ThreadPoolExecutor(max_workers=8) as ex:
            futs = {ex.submit(client.get_report_detail, r["id"]): r for r in rows if r.get("id") is not None}
            done = 0
            for f in as_completed(futs):
                base_row = futs[f]
                done += 1
                try:
                    d = f.result() or {}
                    merged = dict(base_row)
                    merged.update(d)
                    detail_map[base_row["id"]] = merged
                except Exception:
                    detail_map[base_row["id"]] = base_row
                on_progress("status", 20 + int(25 * done / max(total, 1)), f"提取日报计划人员 ({done}/{total})…")
        for r in rows:
            if r.get("id") in detail_map:
                details.append(detail_map[r["id"]])

    people_by_name = {}
    for d in details:
        sg_team = str(d.get("sgTeam") or "").strip()
        sec_name = str(d.get("sectionName") or "").strip()
        rep_code = str(d.get("reportCode") or "").strip()
        content = str(d.get("content") or "").strip()
        st = d.get("status")
        try:
            st_lbl = _STATUS_LABEL_MAP.get(int(st), str(st or ""))
        except Exception:
            st_lbl = str(st or "")
        pts = _extract_work_points(d)
        for u in (d.get("users") or []):
            if not isinstance(u, dict):
                continue
            nm = _clean_spaces(u.get("name") or "")
            if not nm:
                continue
            people_by_name.setdefault(nm, []).append({
                "name": nm,
                "team": sg_team,
                "section": sec_name,
                "reportCode": rep_code,
                "points": pts,
                "pointsStr": "、".join(pts),
                "content": content,
                "status": st_lbl,
                "post": str(u.get("post") or "").strip(),
            })

    return {
        "job_date": dt,
        "report_count": len(details),
        "person_count": len(people_by_name),
        "people_by_name": people_by_name,
        "reports": details,
    }
