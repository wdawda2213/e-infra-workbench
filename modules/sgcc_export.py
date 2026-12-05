# -*- coding: utf-8 -*-
"""把采集结果导出为 Excel（与原版 4 个工作表格式完全一致）。"""
import os
import time
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

ATTR_MAP = {
    "01": "总包自建",
    "02": "专业分包",
    "03": "劳务分包",
}

HEAD_FILL = PatternFill("solid", fgColor="1F6F8B")
HEAD_FONT = Font(color="FFFFFF", bold=True, size=10)
CELL_BORDER = Border(
    left=Side("thin", color="D0D7DE"),
    right=Side("thin", color="D0D7DE"),
    top=Side("thin", color="D0D7DE"),
    bottom=Side("thin", color="D0D7DE"),
)


def _t(v) -> str:
    """统一成字符串并截断，避免超长文本让 Excel 打不开。"""
    if v is None:
        return ""
    s = str(v).strip()
    return s[:30000] if len(s) > 30000 else s


def _style(ws, widths, n_head=1):
    ws.freeze_panes = f"A{n_head + 1}"
    for idx, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(idx)].width = w
    for row in ws.iter_rows(min_row=1, max_row=n_head):
        for c in row:
            c.fill = HEAD_FILL
            c.font = HEAD_FONT
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            c.border = CELL_BORDER
    for row in ws.iter_rows(min_row=n_head + 1, max_row=ws.max_row):
        for c in row:
            c.border = CELL_BORDER
            if not c.alignment or not c.alignment.vertical:
                c.alignment = Alignment(vertical="center")


def _save(wb: Workbook, out_path) -> Path:
    """先存临时文件再改名：目标文件正被 Excel 打开时也不会把结果弄丢。"""
    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    tmp = out.with_name(f".{out.name}.tmp")
    try:
        wb.save(tmp)
    except Exception as e:
        raise RuntimeError(
            f"无法写入文件：{out}\n{e}\n常见原因：同名文件正在 Excel 里打开、目标目录只读、或路径过长。"
        ) from e
    try:
        os.replace(tmp, out)
        return out
    except PermissionError:
        alt = out.with_name(f"{out.stem}_{time.strftime('%H%M%S')}{out.suffix}")
        os.replace(tmp, alt)
        return alt


def export_excel(teams: list, out_path, mode_note: str = "") -> Path:
    wb = Workbook()

    # 1. 班组汇总
    ws = wb.active
    ws.title = "班组汇总"
    head = (
        "序号", "单项工程", "标段名称", "班组名称", "班组属性", "班组类型",
        "系统人数", "实抓人数", "分包单位", "班组负责人", "负责人电话", "班组ID",
    )
    ws.append(head)
    for i, t in enumerate(teams, 1):
        attr = ATTR_MAP.get(_t(t.get("workingTeamAttribute")), _t(t.get("workingTeamAttribute")))
        members = t.get("members") or []
        phone = _t(t.get("leaderPhone"))
        if not phone:
            phone = next((_t(m.get("phone")) for m in members if _t(m.get("post")) == "班组负责人" and _t(m.get("phone"))), "")
        ws.append([
            i,
            _t(t.get("singleProjectName")),
            _t(t.get("biddingSectionName")),
            _t(t.get("workingTeamName")),
            attr,
            _t(t.get("workingTeamType")),
            t.get("menberNum") if t.get("menberNum") is not None else "",
            len(members),
            _t(t.get("subcontractUnitName")),
            _t(t.get("leader")),
            phone,
            _t(t.get("id")),
        ])
    _style(ws, (6, 26, 12, 26, 12, 12, 9, 9, 34, 12, 14, 30))

    # 2. 人员明细
    ws2 = wb.create_sheet("人员明细")
    head2 = ("序号", "标段名称", "班组名称", "姓名", "岗位", "身份证号", "联系方式", "人员属性", "分包单位", "单项工程")
    ws2.append(head2)
    n = 0
    for t in teams:
        for m in (t.get("members") or []):
            n += 1
            ws2.append([
                n,
                _t(t.get("biddingSectionName")),
                _t(t.get("workingTeamName")),
                _t(m.get("name")),
                _t(m.get("post")),
                _t(m.get("idCard")),
                _t(m.get("phone")),
                _t(m.get("attr")),
                _t(t.get("subcontractUnitName")),
                _t(t.get("singleProjectName")),
            ])
    _style(ws2, (6, 12, 26, 12, 16, 22, 16, 13, 34, 26))
    if ws2.max_row >= 1:
        ws2.auto_filter.ref = f"A1:J{ws2.max_row}"

    # 3. 班组人员一览
    ws3 = wb.create_sheet("班组人员一览")
    ws3.append(("标段名称", "班组名称", "班组人数", "人员名单（含岗位）", "负责人"))
    for t in teams:
        members = t.get("members") or []
        names = "；".join(
            f"{_t(m.get('name'))}({_t(m.get('post'))})" if _t(m.get("post")) else _t(m.get("name"))
            for m in members
        )
        ws3.append([
            _t(t.get("biddingSectionName")),
            _t(t.get("workingTeamName")),
            len(members),
            names,
            _t(t.get("leader")),
        ])
    _style(ws3, (12, 26, 9, 70, 12))
    for row in ws3.iter_rows(min_row=2):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")

    # 4. 导出说明
    ws4 = wb.create_sheet("导出说明")
    total_members = sum(len(t.get("members") or []) for t in teams)
    info = [
        ("导出时间", time.strftime("%Y-%m-%d %H:%M:%S")),
        ("数据来源", "e基建2.0 · 班组组建（/base/safe/teamComponent）"),
        ("班组总数", len(teams)),
        ("人员总数", total_members),
        ("导出口径", mode_note or "接口并发直取（queryWorkingTeamPage + queryMemberPage + 岗位字典）"),
    ]
    ws4.append(("项目", "说明"))
    for k, v in info:
        ws4.append([k, v])
    _style(ws4, (16, 62))

    return _save(wb, out_path)
