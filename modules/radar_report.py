# -*- coding: utf-8 -*-
"""生成精美的交互式 HTML 异动日报 & 多 Sheet Excel 异动台账。"""
import html
import json
import os
import time
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from diff_engine import build_chat_brief

HEAD_FILL = PatternFill("solid", fgColor="1F6F8B")
HEAD_FONT = Font(color="FFFFFF", bold=True, size=10)
WARN_FILL = PatternFill("solid", fgColor="FFF4E5")
DANGER_FILL = PatternFill("solid", fgColor="FDECEC")
OK_FILL = PatternFill("solid", fgColor="E9F7EF")
CELL_BORDER = Border(
    left=Side("thin", color="D0D7DE"),
    right=Side("thin", color="D0D7DE"),
    top=Side("thin", color="D0D7DE"),
    bottom=Side("thin", color="D0D7DE"),
)


def _style(ws, widths):
    ws.freeze_panes = "A2"
    for idx, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(idx)].width = w
    for c in ws[1]:
        c.fill = HEAD_FILL
        c.font = HEAD_FONT
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = CELL_BORDER
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        for c in row:
            c.border = CELL_BORDER
            c.alignment = Alignment(vertical="center", wrap_text=True)


def export_diff_excel(report: dict, out_path) -> Path:
    wb = Workbook()
    s = report["summary"]

    # 1. 异动汇总
    ws = wb.active
    ws.title = "异动汇总"
    ws.append(("指标", "数值", "说明"))
    rows = [
        ("生成时间", report["generatedAt"], ""),
        ("对比基准", f"{report['oldLabel']} → {report['newLabel']}", ""),
        ("班组总数", f"{s['newTeams']}（较上次 {s['teamDelta']:+d}）", f"新增 {s['addedTeams']} 个，移出 {s['removedTeams']} 个"),
        ("人员总数", f"{s['newMembers']}（较上次 {s['memberDelta']:+d}）", f"新增 {s['memberAdded']} 人，移出 {s['memberRemoved']} 人，岗位变更 {s['postChanged']} 人"),
        ("关键岗位变动预警", s["keyPostAlerts"], "班组负责人 / 安全员 / 技术员 / 副班长变更"),
        ("一人多班（重复挂靠）", s["multiTeamPersons"], "同一人员同时出现在 2 个及以上班组"),
        ("合规体检异常班组", s["complianceIssues"], "缺负责人/安全员/技术员、人数不符、未绑布控球"),
    ]
    for r in rows:
        ws.append(list(r))
    _style(ws, (22, 28, 48))

    # 2. 人员进出与岗位变更
    ws2 = wb.create_sheet("人员异动明细")
    ws2.append(("异动类型", "标段", "班组名称", "姓名", "原岗位/岗位", "新岗位", "联系方式", "身份证号", "是否关键岗"))
    for m in report["memberAdded"]:
        ws2.append(["新增入班", m["section"], m["teamName"], m["name"], "", m["post"], m["phone"], m["idCard"], "★关键岗" if m["isKeyPost"] else ""])
    for m in report["memberRemoved"]:
        ws2.append(["移出班组", m["section"], m["teamName"], m["name"], m["post"], "", m["phone"], m["idCard"], "★关键岗" if m["isKeyPost"] else ""])
    for m in report["postChanged"]:
        ws2.append(["岗位变更", m["section"], m["teamName"], m["name"], m["oldPost"], m["newPost"], m["phone"], "", "★关键岗" if m["isKeyPost"] else ""])
    _style(ws2, (12, 12, 26, 12, 16, 16, 16, 22, 12))

    # 3. 班组增减
    ws3 = wb.create_sheet("班组增减")
    ws3.append(("变动类型", "标段", "班组名称", "分包单位", "负责人", "人数"))
    for t in report["addedTeams"]:
        ws3.append(["新增班组", t["section"], t["teamName"], t["unit"], t["leader"], t["count"]])
    for t in report["removedTeams"]:
        ws3.append(["移出/解散", t["section"], t["teamName"], t["unit"], t["leader"], t["count"]])
    _style(ws3, (12, 12, 26, 34, 12, 10))

    # 4. 一人多班排查
    ws4 = wb.create_sheet("一人多班排查")
    ws4.append(("姓名", "身份证号", "联系方式", "挂靠班组数", "所在班组及岗位明细"))
    for p in report["multiTeamPersons"]:
        ws4.append([p["name"], p["idCard"], p["phone"], p["teamCount"], p["teamsDesc"]])
    _style(ws4, (12, 22, 16, 12, 70))

    # 5. 合规体检异常
    ws5 = wb.create_sheet("合规体检异常")
    ws5.append(("风险等级", "标段", "班组名称", "负责人", "系统人数", "实抓人数", "异常项", "分包单位"))
    for c in report["complianceIssues"]:
        ws5.append([c["severity"], c["section"], c["teamName"], c["leader"], c["sysNum"], c["actualNum"], c["issues"], c["unit"]])
    _style(ws5, (10, 12, 26, 12, 10, 10, 42, 34))

    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    tmp = out.with_name(f".{out.name}.tmp")
    wb.save(tmp)
    try:
        os.replace(tmp, out)
        return out
    except PermissionError:
        alt = out.with_name(f"{out.stem}_{time.strftime('%H%M%S')}{out.suffix}")
        os.replace(tmp, alt)
        return alt


def export_diff_html(report: dict, out_path) -> Path:
    """生成单文件交互式 HTML 异动日报（零外部依赖，双击即看，支持搜索和一键复制群播报）。"""
    brief_text = build_chat_brief(report)
    data_json = json.dumps(report, ensure_ascii=False).replace("</", "<\\/")
    brief_json = json.dumps(brief_text, ensure_ascii=False).replace("</", "<\\/")
    s = report["summary"]

    page = f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>班组人员每日异动雷达 - {html.escape(report['generatedAt'])}</title>
<style>
  :root {{
    --bg: #f4f6f9; --card: #ffffff; --text: #1f2937; --muted: #6b7280;
    --primary: #1f6f8b; --danger: #dc2626; --warn: #d97706; --ok: #059669; --border: #e5e7eb;
  }}
  * {{ box-sizing: border-box; }}
  body {{ margin: 0; font-family: "Microsoft YaHei", system-ui, sans-serif; background: var(--bg); color: var(--text); }}
  .wrap {{ max-width: 1260px; margin: 0 auto; padding: 24px 20px 48px; }}
  .hero {{
    background: linear-gradient(135deg, #0f4c5c 0%, #1f6f8b 65%, #2b9eb3 100%);
    color: #fff; border-radius: 16px; padding: 22px 28px; display: flex; flex-wrap: wrap;
    justify-content: space-between; align-items: center; gap: 16px; box-shadow: 0 8px 24px rgba(15,76,92,.18);
  }}
  .hero h1 {{ margin: 0 0 6px; font-size: 22px; }}
  .hero .sub {{ font-size: 13px; opacity: .9; }}
  .btn {{
    background: #fff; color: #0f4c5c; border: none; border-radius: 8px; padding: 9px 16px;
    font-weight: 600; cursor: pointer; font-size: 13px; transition: .15s;
  }}
  .btn:hover {{ transform: translateY(-1px); box-shadow: 0 4px 12px rgba(0,0,0,.15); }}
  .kpis {{
    display: grid; grid-template-columns: repeat(auto-fit, minmax(175px, 1fr));
    gap: 14px; margin: 18px 0 20px;
  }}
  .kpi {{
    background: var(--card); border: 1px solid var(--border); border-radius: 12px; padding: 16px 18px;
    box-shadow: 0 2px 8px rgba(0,0,0,.03);
  }}
  .kpi .label {{ font-size: 12px; color: var(--muted); margin-bottom: 6px; }}
  .kpi .val {{ font-size: 26px; font-weight: 700; line-height: 1.1; }}
  .kpi .delta {{ font-size: 12px; margin-top: 6px; color: var(--muted); }}
  .c-danger {{ color: var(--danger); }}
  .c-warn {{ color: var(--warn); }}
  .c-ok {{ color: var(--ok); }}
  .c-primary {{ color: var(--primary); }}
  .toolbar {{
    display: flex; flex-wrap: wrap; gap: 10px; align-items: center; justify-content: space-between;
    margin-bottom: 14px;
  }}
  .tabs {{ display: flex; flex-wrap: wrap; gap: 8px; }}
  .tab {{
    padding: 8px 14px; border-radius: 999px; border: 1px solid var(--border); background: #fff;
    cursor: pointer; font-size: 13px; color: var(--text); font-weight: 500;
  }}
  .tab.active {{ background: var(--primary); color: #fff; border-color: var(--primary); }}
  .search {{
    padding: 8px 14px; border: 1px solid var(--border); border-radius: 8px; width: 260px; font-size: 13px;
  }}
  .panel {{
    background: var(--card); border: 1px solid var(--border); border-radius: 12px;
    overflow: hidden; box-shadow: 0 2px 10px rgba(0,0,0,.03);
  }}
  table {{ width: 100%; border-collapse: collapse; font-size: 13px; }}
  th {{
    background: #f8fafc; text-align: left; padding: 11px 12px; border-bottom: 1px solid var(--border);
    color: #374151; font-weight: 600; white-space: nowrap;
  }}
  td {{ padding: 10px 12px; border-bottom: 1px solid #f1f5f9; vertical-align: top; }}
  tr:hover td {{ background: #f8fafc; }}
  .badge {{
    display: inline-block; padding: 2px 8px; border-radius: 999px; font-size: 12px; font-weight: 600;
  }}
  .b-add {{ background: #dcfce7; color: #166534; }}
  .b-del {{ background: #fee2e2; color: #991b1b; }}
  .b-chg {{ background: #fef3c7; color: #92400e; }}
  .b-key {{ background: #fee2e2; color: #b91c1c; margin-left: 4px; }}
  .empty {{ padding: 36px; text-align: center; color: var(--muted); font-size: 14px; }}
  .toast {{
    position: fixed; right: 24px; bottom: 24px; background: #111827; color: #fff;
    padding: 10px 16px; border-radius: 8px; font-size: 13px; display: none;
  }}
</style>
</head>
<body>
<div class="wrap">
  <div class="hero">
    <div>
      <h1>e基建 2.0 · 班组人员每日异动雷达</h1>
      <div class="sub">生成时间：{html.escape(report['generatedAt'])} &nbsp;|&nbsp; 对比基准：{html.escape(report['oldLabel'])} → {html.escape(report['newLabel'])}</div>
    </div>
    <button class="btn" onclick="copyBrief()">复制群播报文本</button>
  </div>

  <div class="kpis">
    <div class="kpi"><div class="label">当前班组数</div><div class="val c-primary">{s['newTeams']}</div><div class="delta">较上次 {s['teamDelta']:+d}（+{s['addedTeams']} / -{s['removedTeams']}）</div></div>
    <div class="kpi"><div class="label">当前总人数</div><div class="val c-primary">{s['newMembers']}</div><div class="delta">较上次 {s['memberDelta']:+d}（+{s['memberAdded']} / -{s['memberRemoved']}）</div></div>
    <div class="kpi"><div class="label">关键岗位预警</div><div class="val {'c-danger' if s['keyPostAlerts'] else 'c-ok'}">{s['keyPostAlerts']}</div><div class="delta">负责人/安全员/技术员变动</div></div>
    <div class="kpi"><div class="label">岗位变更</div><div class="val {'c-warn' if s['postChanged'] else 'c-ok'}">{s['postChanged']}</div><div class="delta">在班人员岗位调整</div></div>
    <div class="kpi"><div class="label">一人多班排查</div><div class="val {'c-danger' if s['multiTeamPersons'] else 'c-ok'}">{s['multiTeamPersons']}</div><div class="delta">同一人跨班组重复挂靠</div></div>
    <div class="kpi"><div class="label">合规体检异常</div><div class="val {'c-warn' if s['complianceIssues'] else 'c-ok'}">{s['complianceIssues']}</div><div class="delta">缺关键岗/人数不符/缺布控球</div></div>
  </div>

  <div class="toolbar">
    <div class="tabs" id="tabs"></div>
    <input class="search" id="kw" placeholder="搜索姓名、班组、岗位、分包单位…" oninput="render()">
  </div>
  <div class="panel" id="panel"></div>
</div>
<div class="toast" id="toast">已复制到剪贴板</div>

<script>
const REPORT = {data_json};
const BRIEF = {brief_json};

const TABS = [
  {{ id: 'members', label: `人员进出与变更 (${{REPORT.memberAdded.length + REPORT.memberRemoved.length + REPORT.postChanged.length}})` }},
  {{ id: 'key', label: `关键岗位预警 (${{REPORT.keyPostAlerts.length}})` }},
  {{ id: 'teams', label: `班组增减 (${{REPORT.addedTeams.length + REPORT.removedTeams.length}})` }},
  {{ id: 'multi', label: `一人多班排查 (${{REPORT.multiTeamPersons.length}})` }},
  {{ id: 'comp', label: `合规体检异常 (${{REPORT.complianceIssues.length}})` }},
];
let activeTab = 'members';

function esc(s) {{
  return String(s ?? '').replace(/[&<>"']/g, c => ({{'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}}[c]));
}}

function copyBrief() {{
  navigator.clipboard.writeText(BRIEF).then(() => {{
    const t = document.getElementById('toast');
    t.style.display = 'block';
    setTimeout(() => t.style.display = 'none', 1800);
  }}).catch(() => alert(BRIEF));
}}

function renderTabs() {{
  document.getElementById('tabs').innerHTML = TABS.map(t =>
    `<button class="tab ${{t.id === activeTab ? 'active' : ''}}" onclick="activeTab='${{t.id}}';renderTabs();render();">${{t.label}}</button>`
  ).join('');
}}

function render() {{
  const kw = document.getElementById('kw').value.trim().toLowerCase();
  const match = (obj) => !kw || JSON.stringify(obj).toLowerCase().includes(kw);
  const el = document.getElementById('panel');

  if (activeTab === 'members') {{
    const rows = [
      ...REPORT.memberAdded.map(m => ({{ kind: '新增', cls: 'b-add', section: m.section, team: m.teamName, name: m.name, oldP: '-', newP: m.post, phone: m.phone, idCard: m.idCard, key: m.isKeyPost }})),
      ...REPORT.memberRemoved.map(m => ({{ kind: '移出', cls: 'b-del', section: m.section, team: m.teamName, name: m.name, oldP: m.post, newP: '-', phone: m.phone, idCard: m.idCard, key: m.isKeyPost }})),
      ...REPORT.postChanged.map(m => ({{ kind: '改岗', cls: 'b-chg', section: m.section, team: m.teamName, name: m.name, oldP: m.oldPost, newP: m.newPost, phone: m.phone, idCard: '', key: m.isKeyPost }})),
    ].filter(match);
    if (!rows.length) {{ el.innerHTML = '<div class="empty">暂无人员进出或岗位变更记录</div>'; return; }}
    el.innerHTML = `<table><thead><tr><th>类型</th><th>标段</th><th>班组名称</th><th>姓名</th><th>原岗位</th><th>新岗位</th><th>联系方式</th><th>身份证号</th></tr></thead><tbody>` +
      rows.map(r => `<tr><td><span class="badge ${{r.cls}}">${{r.kind}}</span>${{r.key ? '<span class="badge b-key">关键岗</span>' : ''}}</td><td>${{esc(r.section)}}</td><td>${{esc(r.team)}}</td><td><b>${{esc(r.name)}}</b></td><td>${{esc(r.oldP)}}</td><td>${{esc(r.newP)}}</td><td>${{esc(r.phone)}}</td><td>${{esc(r.idCard)}}</td></tr>`).join('') + `</tbody></table>`;
  }} else if (activeTab === 'key') {{
    const rows = REPORT.keyPostAlerts.filter(match);
    if (!rows.length) {{ el.innerHTML = '<div class="empty">暂无关键岗位变动预警</div>'; return; }}
    el.innerHTML = `<table><thead><tr><th>标段</th><th>班组名称</th><th>预警类型</th><th>详情</th></tr></thead><tbody>` +
      rows.map(r => `<tr><td>${{esc(r.section)}}</td><td><b>${{esc(r.teamName)}}</b></td><td><span class="badge b-del">${{esc(r.change)}}</span></td><td>${{esc(r.detail)}}</td></tr>`).join('') + `</tbody></table>`;
  }} else if (activeTab === 'teams') {{
    const rows = [
      ...REPORT.addedTeams.map(t => ({{ ...t, kind: '新增班组', cls: 'b-add' }})),
      ...REPORT.removedTeams.map(t => ({{ ...t, kind: '移出/解散', cls: 'b-del' }})),
    ].filter(match);
    if (!rows.length) {{ el.innerHTML = '<div class="empty">暂无班组增减变动</div>'; return; }}
    el.innerHTML = `<table><thead><tr><th>变动</th><th>标段</th><th>班组名称</th><th>负责人</th><th>人数</th><th>分包单位</th></tr></thead><tbody>` +
      rows.map(r => `<tr><td><span class="badge ${{r.cls}}">${{r.kind}}</span></td><td>${{esc(r.section)}}</td><td><b>${{esc(r.teamName)}}</b></td><td>${{esc(r.leader)}}</td><td>${{r.count}}</td><td>${{esc(r.unit)}}</td></tr>`).join('') + `</tbody></table>`;
  }} else if (activeTab === 'multi') {{
    const rows = REPORT.multiTeamPersons.filter(match);
    if (!rows.length) {{ el.innerHTML = '<div class="empty">未发现一人多班（重复挂靠）人员</div>'; return; }}
    el.innerHTML = `<table><thead><tr><th>姓名</th><th>挂靠班组数</th><th>联系方式</th><th>身份证号</th><th>所在班组及岗位明细</th></tr></thead><tbody>` +
      rows.map(r => `<tr><td><b>${{esc(r.name)}}</b></td><td><span class="badge b-del">${{r.teamCount}} 个</span></td><td>${{esc(r.phone)}}</td><td>${{esc(r.idCard)}}</td><td>${{esc(r.teamsDesc)}}</td></tr>`).join('') + `</tbody></table>`;
  }} else if (activeTab === 'comp') {{
    const rows = REPORT.complianceIssues.filter(match);
    if (!rows.length) {{ el.innerHTML = '<div class="empty">所有班组合规体检全部通过！</div>'; return; }}
    el.innerHTML = `<table><thead><tr><th>风险</th><th>标段</th><th>班组名称</th><th>负责人</th><th>系统/实抓</th><th>异常项</th><th>分包单位</th></tr></thead><tbody>` +
      rows.map(r => `<tr><td><span class="badge ${{r.severity==='高'?'b-del':'b-chg'}}">${{r.severity}}</span></td><td>${{esc(r.section)}}</td><td><b>${{esc(r.teamName)}}</b></td><td>${{esc(r.leader)}}</td><td>${{r.sysNum}} / ${{r.actualNum}}</td><td>${{esc(r.issues)}}</td><td>${{esc(r.unit)}}</td></tr>`).join('') + `</tbody></table>`;
  }}
}}

renderTabs();
render();
</script>
</body>
</html>"""
    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(page, encoding="utf-8")
    return out
