# -*- coding: utf-8 -*-
"""生成日计划审批核对报告（交互式 HTML + Excel 台账）。"""
import html
import os
import time
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HEAD_FILL = PatternFill("solid", fgColor="1F6F8B")
HEAD_FONT = Font(color="FFFFFF", bold=True, size=10)
OK_FILL = PatternFill("solid", fgColor="E9F7EF")
WARN_FILL = PatternFill("solid", fgColor="FFF4E5")
ERR_FILL = PatternFill("solid", fgColor="FDECEC")
BORDER = Border(
    left=Side("thin", color="D0D7DE"),
    right=Side("thin", color="D0D7DE"),
    top=Side("thin", color="D0D7DE"),
    bottom=Side("thin", color="D0D7DE"),
)


def export_approval_excel(results: list, out_path, missing_info: dict = None) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "日计划审批核对明细"
    headers = (
        "序号", "执行结果", "核对结论", "班组名称", "负责人", "计划类型", "跨天计划",
        "计划作业时间", "作业部位(塔号)", "风险等级", "作业票编号", "系统工序", "核对依据 / 不符原因"
    )
    ws.append(headers)
    for idx, r in enumerate(results, 1):
        verdict = "符合条件" if r["pass"] else "不符合"
        detail = "；".join(r["matchNotes"]) if r["pass"] else "；".join(r["reasons"])
        ws.append([
            idx,
            r.get("execResult") or ("预演-拟通过" if r["pass"] else ("预演-拟退回" if r["action"] == "reject" else "预演-跳过")),
            verdict,
            r["teamName"],
            r["leader"],
            r["planType"],
            r["overnight"],
            r["plannedDate"],
            r["tower"],
            f"{r['riskLevel']}级",
            r["ticketNo"],
            r["procedure"],
            detail,
        ])
        fill = OK_FILL if r["pass"] else ERR_FILL
        for c in ws[idx + 1]:
            c.fill = fill
            c.border = BORDER
            c.alignment = Alignment(vertical="center", wrap_text=True)

    ws.freeze_panes = "A2"
    widths = (6, 16, 10, 24, 10, 10, 9, 13, 14, 9, 26, 30, 48)
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    for c in ws[1]:
        c.fill = HEAD_FILL
        c.font = HEAD_FONT
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = BORDER

    # Sheet 2: 未报计划 & 漏项/拆单/票号异常班组
    if missing_info is not None:
        ws2 = wb.create_sheet("未报及漏项异常班组")
        ws2.append(("序号", "提报状态", "漏项 / 拆单 / 票号异常明细", "分包单位", "施工班组", "班组负责人", "联系电话", "计划塔号", "计划施工内容"))
        problem_list = list(missing_info.get("incompleteTeams") or []) + list(missing_info.get("missingTeams") or [])
        for idx, m in enumerate(problem_list, 1):
            ws2.append([
                idx, m["status"], m.get("issueDetail", ""), m["unit"], m["teamRaw"], m["leader"], m["phone"], m["towers"], m["content"]
            ])
            fill = ERR_FILL if m.get("level") == "miss" else WARN_FILL
            for c in ws2[idx + 1]:
                c.fill = fill
                c.border = BORDER
                c.alignment = Alignment(vertical="center", wrap_text=True)
        ws2.freeze_panes = "A2"
        for i, w in enumerate((6, 18, 42, 14, 18, 12, 16, 22, 46), 1):
            ws2.column_dimensions[get_column_letter(i)].width = w
        for c in ws2[1]:
            c.fill = HEAD_FILL
            c.font = HEAD_FONT
            c.alignment = Alignment(horizontal="center", vertical="center")
            c.border = BORDER

        # Sheet 3: 全部计划班组提报总览
        ws3 = wb.create_sheet("全部计划班组提报总览")
        ws3.append(("序号", "提报状态", "系统提报条数", "漏项 / 拆单 / 票号异常明细", "分包单位", "施工班组", "班组负责人", "联系电话", "计划塔号", "计划施工内容"))
        for idx, m in enumerate(missing_info.get("allPlanStatus") or [], 1):
            ws3.append([
                idx, m["status"], m["sysRows"], m.get("issueDetail", ""), m["unit"], m["teamRaw"], m["leader"], m["phone"], m["towers"], m["content"]
            ])
            lv = m.get("level")
            fill = ERR_FILL if lv == "miss" else (WARN_FILL if lv == "warn" else OK_FILL)
            for c in ws3[idx + 1]:
                c.fill = fill
                c.border = BORDER
                c.alignment = Alignment(vertical="center", wrap_text=True)
        ws3.freeze_panes = "A2"
        for i, w in enumerate((6, 18, 12, 42, 14, 18, 12, 16, 22, 46), 1):
            ws3.column_dimensions[get_column_letter(i)].width = w
        for c in ws3[1]:
            c.fill = HEAD_FILL
            c.font = HEAD_FONT
            c.alignment = Alignment(horizontal="center", vertical="center")
            c.border = BORDER

        # Sheet 4: 同票分批对账明细（系统卡片数 vs 合并后真实计划数）
        ws4 = wb.create_sheet("同票分批对账明细")
        raw_c = missing_info.get("rawCardCount", 0)
        mrg_c = missing_info.get("mergedPlanCount", 0)
        diff_c = missing_info.get("splitCardDiff", 0)
        msplits = missing_info.get("mergedSplits") or []
        ws4.append((
            f"数量对账汇总：系统原始卡片 {raw_c} 条 → 同票合并后真实计划 {mrg_c} 条（共 {len(msplits)} 处同票拆成多条，多出 {diff_c} 张卡片）",
        ))
        ws4.merge_cells("A1:H1")
        ws4["A1"].font = Font(bold=True, size=11, color="0F4C5C")
        ws4["A1"].alignment = Alignment(vertical="center")
        ws4.append(("序号", "班组负责人", "施工班组", "作业塔号", "统一作业票号", "拆成条数", "多出卡片数", "各批次提报时间与工序"))
        info_fill = PatternFill("solid", fgColor="EFF6FF")
        for idx, sp in enumerate(msplits, 1):
            ws4.append([
                idx, sp["leader"], sp.get("teamName", ""), sp["towers"], sp["ticketNo"],
                f"{sp['cardCount']}条", f"+{sp['extraCards']}", sp["batches"],
            ])
            for c in ws4[idx + 2]:
                c.fill = info_fill
                c.border = BORDER
                c.alignment = Alignment(vertical="center", wrap_text=True)
        ws4.freeze_panes = "A3"
        for i, w in enumerate((6, 12, 22, 16, 26, 10, 11, 46), 1):
            ws4.column_dimensions[get_column_letter(i)].width = w
        for c in ws4[2]:
            c.fill = HEAD_FILL
            c.font = HEAD_FONT
            c.alignment = Alignment(horizontal="center", vertical="center")
            c.border = BORDER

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


def export_approval_html(results: list, meta: dict, out_path, missing_info: dict = None, missing_brief: str = "") -> Path:
    import json
    n_total = len(results)
    n_pass = sum(1 for r in results if r["pass"])
    n_fail = n_total - n_pass
    miss_list = (missing_info or {}).get("missingTeams") or []
    inc_list = (missing_info or {}).get("incompleteTeams") or []
    msplits = (missing_info or {}).get("mergedSplits") or []
    raw_c = (missing_info or {}).get("rawCardCount", 0)
    mrg_c = (missing_info or {}).get("mergedPlanCount", 0)
    diff_c = (missing_info or {}).get("splitCardDiff", 0)
    n_plan = (missing_info or {}).get("totalPlanTeams", 0)
    n_comp = (missing_info or {}).get("completeCount", 0)
    n_inc = len(inc_list)
    n_miss = len(miss_list)
    brief_js = json.dumps(missing_brief or "", ensure_ascii=False).replace("</", "<\\/")

    rows_html = []
    for i, r in enumerate(results, 1):
        cls = "ok" if r["pass"] else "err"
        exec_txt = r.get("execResult") or ("拟通过" if r["pass"] else ("拟退回" if r["action"] == "reject" else "跳过不审"))
        detail = "；".join(r["matchNotes"]) if r["pass"] else "；".join(r["reasons"])
        rows_html.append(f"""
        <tr class="{cls}">
          <td>{i}</td>
          <td><span class="badge {cls}">{html.escape(exec_txt)}</span></td>
          <td><b>{html.escape(r['leader'])}</b><div class="sub">{html.escape(r['teamName'])}</div></td>
          <td>{html.escape(r['planType'])} / 跨天:{html.escape(r['overnight'])}</td>
          <td>{html.escape(r['plannedDate'])}</td>
          <td><b>{html.escape(r['tower'])}</b></td>
          <td>{r['riskLevel']}级</td>
          <td>{html.escape(r['procedure'])}</td>
          <td>{html.escape(detail)}</td>
        </tr>""")

    inc_rows_html = []
    for i, m in enumerate(inc_list, 1):
        inc_rows_html.append(f"""
        <tr class="warn">
          <td>{i}</td>
          <td><span class="badge warn">{html.escape(m['status'])}</span></td>
          <td><b>{html.escape(m.get('issueDetail', ''))}</b></td>
          <td>{html.escape(m['unit'])}</td>
          <td><b>{html.escape(m['leader'])}</b><div class="sub">{html.escape(m['phone'])}</div></td>
          <td><b>{html.escape(m['towers'])}</b></td>
          <td>{html.escape(m['content'])}</td>
        </tr>""")

    miss_rows_html = []
    for i, m in enumerate(miss_list, 1):
        miss_rows_html.append(f"""
        <tr class="err">
          <td>{i}</td>
          <td><span class="badge err">未报计划</span></td>
          <td>{html.escape(m['unit'])}</td>
          <td>{html.escape(m['teamRaw'])}</td>
          <td><b>{html.escape(m['leader'])}</b></td>
          <td>{html.escape(m['phone'])}</td>
          <td><b>{html.escape(m['towers'])}</b></td>
          <td>{html.escape(m['content'])}</td>
        </tr>""")

    split_rows_html = []
    for i, sp in enumerate(msplits, 1):
        split_rows_html.append(f"""
        <tr class="info">
          <td>{i}</td>
          <td><b>{html.escape(sp['leader'])}</b><div class="sub">{html.escape(sp.get('teamName', ''))}</div></td>
          <td><b>{html.escape(sp['towers'])}</b></td>
          <td>{html.escape(sp['ticketNo'])}</td>
          <td><span class="badge info">拆成 {sp['cardCount']} 条 (+{sp['extraCards']})</span></td>
          <td>{html.escape(sp['batches'])}</td>
        </tr>""")

    page = f"""<!DOCTYPE html>
<html lang="zh-CN"><head><meta charset="UTF-8"><title>日计划审批与未报核查报告</title>
<style>
  body {{ margin:0; font-family:"Microsoft YaHei",sans-serif; background:#f4f6f9; color:#1f2937; }}
  .wrap {{ max-width:1360px; margin:0 auto; padding:20px 20px 44px; }}
  .head {{ background:linear-gradient(135deg,#0f4c5c,#1f6f8b); color:#fff; padding:20px 26px; border-radius:14px; margin-bottom:16px; display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:12px; }}
  .head h1 {{ margin:0 0 6px; font-size:21px; }}
  .btn {{ background:#fff; color:#0f4c5c; border:none; border-radius:8px; padding:9px 15px; font-weight:600; cursor:pointer; font-size:13px; }}
  .kpis {{ display:flex; gap:14px; margin-bottom:18px; flex-wrap:wrap; }}
  .kpi {{ background:#fff; border:1px solid #e5e7eb; border-radius:10px; padding:14px 20px; min-width:155px; }}
  .kpi .l {{ font-size:12px; color:#6b7280; }}
  .kpi .v {{ font-size:24px; font-weight:700; margin-top:4px; }}
  h2 {{ font-size:16px; margin:20px 0 10px; color:#0f4c5c; }}
  table {{ width:100%; border-collapse:collapse; background:#fff; border-radius:12px; overflow:hidden; font-size:13px; box-shadow:0 2px 8px rgba(0,0,0,.03); }}
  th {{ background:#f8fafc; padding:11px 10px; text-align:left; border-bottom:1px solid #e5e7eb; }}
  td {{ padding:10px; border-bottom:1px solid #f1f5f9; vertical-align:top; }}
  tr.ok td {{ background:#f6fef9; }}
  tr.warn td {{ background:#fffbeb; }}
  tr.err td {{ background:#fff7f7; }}
  tr.info td {{ background:#eff6ff; }}
  .badge {{ display:inline-block; padding:3px 9px; border-radius:999px; font-size:12px; font-weight:600; }}
  .badge.ok {{ background:#dcfce7; color:#166534; }}
  .badge.warn {{ background:#fef3c7; color:#b45309; }}
  .badge.err {{ background:#fee2e2; color:#991b1b; }}
  .badge.info {{ background:#dbeafe; color:#1d4ed8; }}
  .sub {{ font-size:11px; color:#6b7280; margin-top:2px; }}
</style></head><body><div class="wrap">
  <div class="head">
    <div>
      <h1>e基建 2.0 · 日计划审批 &amp; 未报/漏项/拆单核查报告（{html.escape(meta.get('mode', '预演'))}）</h1>
      <div>执行时间：{time.strftime('%Y-%m-%d %H:%M:%S')} | 提报日期：{html.escape(meta.get('applyDate', ''))} | 目标作业日期：{html.escape(meta.get('targetDate', ''))}</div>
    </div>
    <button class="btn" onclick="copyBrief()">复制未报及漏项催报群通知</button>
  </div>
  <div class="kpis">
    <div class="kpi"><div class="l">系统原始卡片</div><div class="v">{raw_c}</div></div>
    <div class="kpi"><div class="l">真实合并计划数</div><div class="v" style="color:#1d4ed8">{mrg_c}</div><div class="sub">{f'同票拆单多出 +{diff_c} 卡' if diff_c else '无拆单误差'}</div></div>
    <div class="kpi"><div class="l">本次待审批明细</div><div class="v">{n_total}</div></div>
    <div class="kpi"><div class="l">符合规则（通过）</div><div class="v" style="color:#059669">{n_pass}</div></div>
    <div class="kpi"><div class="l">不符合/异常拦截</div><div class="v" style="color:#dc2626">{n_fail}</div></div>
    <div class="kpi"><div class="l">已齐报班组</div><div class="v" style="color:#059669">{n_comp}/{n_plan}</div></div>
    <div class="kpi"><div class="l">漏项/异常班组</div><div class="v" style="color:#d97706">{n_inc}</div></div>
    <div class="kpi"><div class="l">未报计划班组</div><div class="v" style="color:#dc2626">{n_miss}</div></div>
  </div>

  <h2>一、待审批日计划核对明细（{n_total} 条）</h2>
  <table>
    <thead><tr><th>#</th><th>执行状态</th><th>班组/负责人</th><th>类型/跨天</th><th>作业日期</th><th>作业部位</th><th>风险</th><th>系统工序</th><th>核对依据 / 不符原因</th></tr></thead>
    <tbody>{''.join(rows_html) if rows_html else '<tr><td colspan="9" style="text-align:center;padding:28px;color:#6b7280">暂无待审批日计划记录</td></tr>'}</tbody>
  </table>

  <h2>二、已报但漏项 / 同基础拆单 / 票号不一致班组（共 {n_inc} 个）</h2>
  <table>
    <thead><tr><th>#</th><th>异常类型</th><th>漏项 / 拆单 / 票号异常明细</th><th>分包单位</th><th>负责人 / 电话</th><th>计划塔号</th><th>计划施工内容</th></tr></thead>
    <tbody>{''.join(inc_rows_html) if inc_rows_html else '<tr><td colspan="7" style="text-align:center;padding:22px;color:#059669">已提报班组均无漏报分项、同基础拆单或票号不一致问题！</td></tr>'}</tbody>
  </table>

  <h2>三、未报计划班组核查（共 {n_miss} 个班组尚未提报）</h2>
  <table>
    <thead><tr><th>#</th><th>状态</th><th>分包单位</th><th>施工班组</th><th>负责人</th><th>联系电话</th><th>计划塔号</th><th>计划施工内容</th></tr></thead>
    <tbody>{''.join(miss_rows_html) if miss_rows_html else '<tr><td colspan="8" style="text-align:center;padding:22px;color:#059669">全部计划班组均已提报日计划！</td></tr>'}</tbody>
  </table>

  <h2>四、同票分批提报对账明细（系统 {raw_c} 卡 → 真实 {mrg_c} 条，共 {len(msplits)} 处同票拆成多条）</h2>
  <table>
    <thead><tr><th>#</th><th>班组负责人</th><th>作业塔号</th><th>统一作业票号</th><th>拆分情况</th><th>各批次提报时间与工序</th></tr></thead>
    <tbody>{''.join(split_rows_html) if split_rows_html else '<tr><td colspan="6" style="text-align:center;padding:22px;color:#059669">今日无同票分批拆单记录，系统卡片数与真实计划数完全一致！</td></tr>'}</tbody>
  </table>
</div>
<script>
const BRIEF = {brief_js};
function copyBrief() {{
  navigator.clipboard.writeText(BRIEF).then(() => alert('已复制未报催报群通知，可直接粘贴发群！')).catch(() => alert(BRIEF));
}}
</script>
</body></html>"""
    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(page, encoding="utf-8")
    return out
