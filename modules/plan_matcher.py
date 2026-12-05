# -*- coding: utf-8 -*-
"""
e基建2.0 日计划全自动审批 · 表格解析与模糊核对引擎
================================================
功能：
  1. 解析《明日施工计划》表格（支持 .xlsx / .csv，自动兼容换行、手机号混排、多塔与区间写法）；
  2. 输电施工工序智能模糊匹配（同义词簇 + 关键词重叠 + 相似度，容忍非标准写法如“吊放/吊装”“深测管/声测管”）；
  3. 全量可配置审批变量（计划类型=次日、跨天=否、作业日期、风险等级上限、白/黑名单、跳过/退回模式）。
"""
import csv
import dataclasses
import difflib
import re
from pathlib import Path

import openpyxl


@dataclasses.dataclass
class RuleConfig:
    require_next_day_plan: bool = True      # 计划类型必须为“次日”（additionalPlanFlag == 0）
    require_not_overnight: bool = True      # 跨天计划必须为“否”（workOvernightFlag == 0）
    check_planned_date: bool = True         # 校验计划作业时间
    target_work_date: str = ""              # 目标计划作业日期 YYYY-MM-DD（空则不限制）
    check_leader: bool = True               # 班组负责人必须在表格中
    check_tower: bool = True                # 作业部位（塔号）必须匹配表格
    check_procedure: bool = True            # 工序必须模糊匹配表格
    min_risk_level_auto: int = 1            # 允许自动通过的最高风险等级（数值越小风险越高：1=一级..5=五级；例如设3表示仅自动过三/四/五级）
    leader_blacklist: list = dataclasses.field(default_factory=list)  # 强制跳过/拦截的班组负责人
    leader_whitelist: list = dataclasses.field(default_factory=list)  # 免检工序/塔号的放行负责人（仍校验次日与跨天）
    check_split_cards: bool = True          # 拦截同班组同基础拆成多条日计划卡片 / 同工序重复提报
    block_incomplete_team: bool = False     # 班组存在漏报分项时是否暂停该班组自动通过（False=已报合规项照常通过，核查表标橙提示）
    optional_transport: bool = True         # 人力、车辆等工地运输可报可不报（豁免漏报提示，且允许合规班组附带提报）
    fail_action: str = "skip"               # "skip"=跳过不审，"reject"=自动退回
    reject_reason_prefix: str = ""


# 可报可不报的辅助工序簇（依据现场口径：人力、车辆等工地运输可报可不报）
OPTIONAL_PROCEDURE_CLUSTERS = {"工地运输"}

# 输电工程标准风险工序同义词簇（基于《风险底数一本账》12类标准工序 + 近期日计划实际用语校准）
PROCEDURE_CLUSTERS = [
    ("金属索道架设", ["索道架设", "索道安装", "索道搭设"]),
    ("金属索道运输与拆除", ["索道运输", "索道拆除", "索道拆运", "货运索道"]),
    ("工地运输", ["人力", "车辆", "畜力", "工地运输", "材料运输", "栈桥", "汽车运输"]),
    ("人工挖孔开挖", ["人工开挖", "人工挖孔", "小于16m", "5m小于16m", "人工挖坑", "土石方开挖", "基坑开挖"]),
    ("挖孔基础机械开挖", ["机械开挖", "机械挖坑", "挖孔基础机械"]),
    ("灌注桩基础", ["机械冲", "钻孔灌注桩", "冲孔", "钻孔", "旋挖", "灌注桩基础作业", "灌注桩成孔", "灌注桩基础机械开挖"]),
    ("钢筋与声测管", ["声测管", "深测管", "钢筋绑扎", "绑扎安装", "钢筋声测管"]),
    ("钢筋加工与吊放", ["钢筋加工", "吊放", "吊装", "钢筋笼"]),
    ("混凝土浇筑", ["混凝土", "浇筑", "浇制", "商混", "现浇", "砼"]),
    ("接地与回填", ["开掘敷设", "焊接回填", "开掘", "敷设", "接地", "接地焊接", "接地敷设", "回填", "基坑回填", "接地体"]),
    ("架空线路复测", ["架空线路复测", "线路复测", "复测", "分坑", "测量"]),
    ("搭设平台", ["搭设平台", "平台搭设", "作业平台", "脚手架"]),
    ("模板与养护", ["支模", "拆模", "模板", "养护", "基础养护"]),
    ("铁塔组立", ["组塔", "铁塔组立", "抱杆", "塔材", "吊车组塔"]),
    ("架线施工", ["架线", "放线", "紧线", "牵张", "导地线", "附件安装", "压接"]),
    ("边坡与防护", ["边坡", "护坡", "挡土墙", "排水沟", "水保", "基面"]),
    ("临建与修路", ["修路", "便道", "临建", "场地平整", "砍青", "清表"]),
]

# 常见错别字/缩写归一化
SYNONYM_REPLACE = [
    ("深测管", "声测管"),
    ("吊放", "吊装"),
    ("浇制", "浇筑"),
    ("砼", "混凝土"),
    ("–", "-"),
    ("—", "-"),
    ("－", "-"),
    ("~", "-"),
    ("～", "-"),
]


def _norm_text(s: str) -> str:
    s = str(s or "").strip()
    for a, b in SYNONYM_REPLACE:
        s = s.replace(a, b)
    s = re.sub(r"\s+", "", s)
    return s


def extract_person_name(raw: str) -> str:
    """从 '张某某\\n13800000000'、'李某某\\n班组'、'线路施工-一班' 中提取纯人名。"""
    s = str(raw or "").strip()
    if not s:
        return ""
    # 去掉手机号、数字、括号、班组后缀
    s = re.sub(r"\d+", " ", s)
    s = re.sub(r"(班组|施工班组|\d+班|班|索道|线路基础|基础|灌注桩|[-_/、，,（）()\s]+)", " ", s)
    parts = [p.strip() for p in s.split() if len(p.strip()) >= 2]
    return parts[0] if parts else ""


def extract_towers(text: str) -> set:
    """
    提取文本中的全部塔号集合，支持单塔(2L072)、多塔(2R070、2L074)、
    以及同侧区间(2L067-2L068 -> {2L067, 2L068})、跨侧连接(2L046-2R046 -> {2L046, 2R046})。
    """
    norm = _norm_text(text).upper()
    towers = set()

    # 1. 处理区间如 2L067-2L070
    for m in re.finditer(r"([12])([LR])(\d{3})-([12])([LR])(\d{3})", norm):
        l1, s1, n1, l2, s2, n2 = m.group(1), m.group(2), int(m.group(3)), m.group(4), m.group(5), int(m.group(6))
        t1 = f"{l1}{s1}{n1:03d}"
        t2 = f"{l2}{s2}{n2:03d}"
        towers.add(t1)
        towers.add(t2)
        if l1 == l2 and s1 == s2 and 0 < (n2 - n1) <= 15:
            for k in range(n1, n2 + 1):
                towers.add(f"{l1}{s1}{k:03d}")

    # 2. 提取所有独立塔号
    for m in re.finditer(r"[12][LR]\d{3}", norm):
        towers.add(m.group(0))
    return towers


def fuzzy_match_procedure(sys_proc: str, plan_content: str, optional_transport: bool = True) -> tuple:
    """
    模糊判断系统工序 sys_proc 是否与表格施工内容 plan_content 匹配。
    返回 (matched: bool, reason: str)。
    """
    sp = _norm_text(sys_proc)
    pc = _norm_text(plan_content)
    if not sp:
        return True, "系统工序为空"
    if not pc:
        return False, "计划表施工内容为空"

    # 去掉塔号干扰，专注工序文本
    pc_clean = re.sub(r"[12][LR]\d{3}(?:-[12][LR]\d{3})?", "", pc, flags=re.I)

    # 1. 直接包含（如“混凝土浇筑” in “混凝土浇筑作业”）
    if sp in pc_clean or (len(pc_clean) >= 4 and pc_clean in sp):
        return True, "文本直接包含匹配"

    # 2. 专业同义词簇匹配（基于《风险底数一本账》12类标准工序校准）
    sys_clusters = []
    plan_clusters = []
    for cname, kws in PROCEDURE_CLUSTERS:
        if any(kw in sp for kw in kws):
            sys_clusters.append(cname)
        if any(kw in pc_clean for kw in kws):
            plan_clusters.append(cname)

    hit = set(sys_clusters) & set(plan_clusters)
    if hit:
        return True, f"工序簇模糊命中({'/'.join(sorted(hit))})"

    # 2.5 现场口径：人力、车辆等工地运输可报可不报（只要班组与塔号在计划内，附带提报运输自动放行）
    if optional_transport and (set(sys_clusters) & OPTIONAL_PROCEDURE_CLUSTERS):
        return True, "工地运输(可报可不报放行)"

    # 若系统工序与计划内容均已识别出明确的标准工序簇但完全无交集（如“索道架设” vs “索道运输与拆除”），直接判不符，避免字符相似度误匹配
    if sys_clusters and plan_clusters:
        return False, f"计划表中无此工序「{sys_proc[:24]}」(计划内容:{plan_content[:26]})"

    # 3. 兜底：仅当存在未收录的新工序词时，按分号/顿号拆段做相似度匹配
    sp_core = re.sub(r"[（(].*?[)）]", "", sp)  # 去括号补充说明
    segments = [seg for seg in re.split(r"[、，,;；/]+", pc_clean) if len(seg) >= 2]
    best_ratio = 0.0
    best_seg = ""
    for seg in segments:
        r = difflib.SequenceMatcher(None, sp_core, seg).ratio()
        if r > best_ratio:
            best_ratio = r
            best_seg = seg
    if best_ratio >= 0.52:
        return True, f"字符相似度命中({best_ratio:.0%}≈{best_seg})"

    return False, f"计划表中无此工序「{sys_proc[:24]}」(计划内容:{plan_content[:26]})"


def _find_header_in_rows(raw_rows: list) -> tuple:
    """在表格前 10 行寻找表头，返回 (head_idx, col_map)。"""
    for i, r in enumerate(raw_rows[:10]):
        joined = " ".join(str(c or "") for c in r)
        if ("负责人" in joined or "施工班组" in joined) and ("施工内容" in joined or "作业内容" in joined or "工序" in joined):
            col_map = {}
            for j, cell in enumerate(r):
                cs = str(cell or "").strip()
                if "施工班组" in cs or cs == "班组":
                    col_map["team"] = j
                elif "负责人" in cs:
                    col_map["leader"] = j
                elif "安全员" in cs:
                    col_map["safe"] = j
                elif "技术员" in cs:
                    col_map["tech"] = j
                elif "分包单位" in cs or "单位" in cs:
                    col_map["unit"] = j
                elif "施工内容" in cs or "作业内容" in cs:
                    col_map["content"] = j
                elif "明日施工人数" in cs or "施工人数" in cs:
                    col_map["headcount"] = j
            if "content" in col_map:
                return i, col_map
    return None, {}


def load_plan_table(path) -> dict:
    """
    读取《明日施工计划》表格（支持 .xlsx / .csv），返回：
    {
      "rows": [...],
      "by_leader": { "郑中": [row1, ...], ... },
      "sheetName": str,
    }
    兼容多 Sheet 工作簿（自动定位含“明日施工计划”表头的 Sheet，如表2），
    并在遇到连续空行（>=2行）或合计行时自动截断，跳过下方“留存模板数据”。
    """
    p = Path(path)
    if not p.exists():
        raise FileNotFoundError(f"未找到日计划参考表格：{p}")

    raw_rows = []
    sheet_name = ""
    head_idx = None
    col_map = {}

    if p.suffix.lower() == ".csv":
        text = None
        for enc in ("utf-8-sig", "utf-8", "gb18030", "gbk"):
            try:
                text = p.read_text(encoding=enc)
                break
            except Exception:
                pass
        if text is None:
            raise RuntimeError("无法识别 CSV 文件编码，请另存为 UTF-8 或 Excel(.xlsx)。")
        reader = csv.reader(text.splitlines())
        raw_rows = [list(r) for r in reader]
        head_idx, col_map = _find_header_in_rows(raw_rows)
        sheet_name = "CSV"
    else:
        wb = openpyxl.load_workbook(str(p), data_only=True)
        candidates = []
        for sname in wb.sheetnames:
            ws = wb[sname]
            s_rows = [["" if c is None else str(c) for c in row] for row in ws.iter_rows(values_only=True)]
            hi, cm = _find_header_in_rows(s_rows)
            if hi is not None:
                top_txt = " ".join(str(c or "") for r in s_rows[: hi + 1] for c in r[:6])
                score = 0
                if "明日施工计划" in top_txt or "明日施工计划" in sname:
                    score += 20
                elif "日计划" in top_txt or "日计划" in sname:
                    score += 10
                if sname == "Sheet2" or "表2" in sname:
                    score += 5
                candidates.append((score, sname, s_rows, hi, cm))
        if candidates:
            candidates.sort(key=lambda x: x[0], reverse=True)
            _, sheet_name, raw_rows, head_idx, col_map = candidates[0]

    if head_idx is None or "content" not in col_map:
        raise RuntimeError("未在表格中识别到表头（需包含「工作负责人/施工班组」和「施工内容」列）。")

    rows = []
    by_leader = {}
    empty_streak = 0
    for idx, r in enumerate(raw_rows[head_idx + 1 :], start=head_idx + 2):
        def get_col(k):
            j = col_map.get(k)
            return str(r[j]).strip() if (j is not None and j < len(r) and r[j] is not None) else ""

        nonempty_any = any(str(c or "").strip() for c in r[:15])
        if not nonempty_any:
            empty_streak += 1
            # 读到真实日计划后，遇到连续 >=2 行空行即视为与下方留存模板数据的分隔区，立即截断
            if rows and empty_streak >= 2:
                break
            continue
        empty_streak = 0

        head_cells = "".join(str(c or "").strip() for c in r[:4])
        if any(k in head_cells for k in ("合计", "总计", "小计")):
            break

        content = get_col("content")
        leader_raw = get_col("leader")
        team_raw = get_col("team")
        if not content and not leader_raw and not team_raw:
            continue

        leader = extract_person_name(leader_raw) or extract_person_name(team_raw)
        if not leader:
            continue

        phone_m = re.search(r"1[3-9]\d{9}", leader_raw)
        phone = phone_m.group(0) if phone_m else ""
        towers = extract_towers(content)
        rec = {
            "excelRow": idx,
            "leader": leader,
            "phone": phone,
            "teamRaw": team_raw.replace("\n", ""),
            "unit": get_col("unit"),
            "content": content.replace("\n", " "),
            "towers": sorted(towers),
            "towersSet": towers,
        }
        rows.append(rec)
        by_leader.setdefault(leader, []).append(rec)

    return {"rows": rows, "by_leader": by_leader, "sheetName": sheet_name}


def extract_procedure_clusters(text: str) -> list:
    """从施工内容或系统工序中提取命中的标准工序簇（有序去重）。"""
    norm = _norm_text(text)
    if not norm:
        return []
    clean = re.sub(r"[12][LR]\d{3}(?:-[12][LR]\d{3})?", "", norm, flags=re.I)
    hits = []
    for cname, kws in PROCEDURE_CLUSTERS:
        if any(kw in clean for kw in kws):
            hits.append(cname)
    return hits


def analyze_card_anomalies(all_cards: list, target_work_date: str = "") -> dict:
    """
    扫描全量日计划卡片，识别三类高频提报异常：
      1. 同基础拆单：同一班组、同一作业部位(塔号)、同一天，本应合在一条日计划卡片中，却拆成了 >=2 张独立卡片；
      2. 同基础票号不一致：同一班组、同一作业部位(塔号)下的各道工序，关联了 >=2 个不同的作业票号（会导致次日变成两个票）；
      3. 重复提报：同一班组、同一作业部位(塔号)、同一工序簇，被重复提报了 >=2 次。
    """
    tower_cards = {}    # (leader, tower) -> {card_key: {"batch": str, "procs": []}}
    tower_tickets = {}  # (leader, tower) -> set of ticketNo
    proc_occ = {}       # (leader, tower, proc_key) -> count
    ticket_cards = {}   # (leader, ticketNo) -> {card_key: {"batch": str, "teamName": str, "towers": set, "procs": []}}
    card_tickets = {}   # card_key -> {"leader": str, "teamName": str, "batch": str, "tickets": {ticketNo: {"towers": set, "procs": []}}}
    active_cards = set()

    for c_idx, card in enumerate(all_cards or []):
        leader = str(card.get("teamPerson") or "").strip() or extract_person_name(card.get("teamName") or "")
        if not leader:
            continue
        team_name = str(card.get("teamName") or "").strip()
        batch_no = str(card.get("batchNo") or "").strip()
        card_key = str(card.get("id") or batch_no or f"card_{c_idx}")
        batch_short = batch_no[11:16] if len(batch_no) >= 16 else (batch_no or f"卡片{c_idx + 1}")

        for tk in (card.get("dailyTicketList") or []):
            tk_no_parent = str(tk.get("ticketNo") or "").strip()
            for rk in (tk.get("dailyRiskList") or []):
                pdate = str(rk.get("plannedStartDate") or "")[:10]
                if target_work_date and pdate and pdate != target_work_date:
                    continue
                active_cards.add(card_key)
                tw_raw = str(rk.get("workSiteName") or "").strip()
                towers = sorted(extract_towers(tw_raw)) or ([tw_raw] if tw_raw else [])
                proc_raw = str(rk.get("workProcedure") or "").strip()
                p_clusters = extract_procedure_clusters(proc_raw)
                proc_key = p_clusters[0] if p_clusters else _norm_text(proc_raw)[:16]
                ticket_no = str(rk.get("ticketNo") or tk_no_parent or "").strip()

                if ticket_no:
                    tc_dict = ticket_cards.setdefault((leader, ticket_no), {})
                    tc_entry = tc_dict.setdefault(card_key, {"batch": batch_short, "teamName": team_name, "towers": set(), "procs": []})
                    tc_entry["towers"].update(towers)
                    tc_entry["procs"].append(proc_key or proc_raw[:12])

                    ct_card = card_tickets.setdefault(card_key, {"leader": leader, "teamName": team_name, "batch": batch_short, "tickets": {}})
                    ct_tk = ct_card["tickets"].setdefault(ticket_no, {"towers": set(), "procs": []})
                    ct_tk["towers"].update(towers)
                    ct_tk["procs"].append(proc_key or proc_raw[:12])

                for tw in towers:
                    cdict = tower_cards.setdefault((leader, tw), {})
                    entry = cdict.setdefault(card_key, {"batch": batch_short, "procs": []})
                    entry["procs"].append(proc_key or proc_raw[:12])
                    if ticket_no:
                        tower_tickets.setdefault((leader, tw), set()).add(ticket_no)
                    if proc_key:
                        proc_occ[(leader, tw, proc_key)] = proc_occ.get((leader, tw, proc_key), 0) + 1

    split_by_lt = {}
    ticket_mismatch_by_lt = {}
    dup_by_ltp = {}
    by_leader = {}
    merged_splits = []
    merged_by_leader = {}
    total_extra_cards = 0
    total_multi_ticket_extra = 0

    for (leader, ticket_no), cdict in sorted(ticket_cards.items()):
        if len(cdict) >= 2:
            extra = len(cdict) - 1
            total_extra_cards += extra
            all_tw = sorted({t for v in cdict.values() for t in v["towers"]})
            tw_str = "、".join(all_tw) if all_tw else "未标塔号"
            tk_short = ticket_no[-9:] if len(ticket_no) > 12 else ticket_no
            team_name = next((v["teamName"] for v in cdict.values() if v["teamName"]), "")
            batch_details = []
            for v in cdict.values():
                p_txt = "/".join(dict.fromkeys(v["procs"]))
                batch_details.append(f"{v['batch']}({p_txt})" if p_txt else v["batch"])
            batches_str = " + ".join(batch_details)
            short_msg = f"同票分批：塔号「{tw_str}」(票{tk_short})拆成 {len(cdict)} 条提报[{batches_str}]，已合并计为 1 条"
            rec = {
                "kind": "same_ticket_split",
                "leader": leader,
                "teamName": team_name,
                "towers": tw_str,
                "ticketNo": ticket_no,
                "ticketShort": tk_short,
                "cardCount": len(cdict),
                "extraCards": extra,
                "batches": batches_str,
                "msg": short_msg,
            }
            merged_splits.append(rec)
            merged_by_leader.setdefault(leader, []).append(short_msg)

    # 一卡含多票（同一张日计划卡片内包含多个不同作业票号 → 拆算为多条独立真实计划）
    for card_key, cinfo in sorted(card_tickets.items()):
        tks = cinfo["tickets"]
        if len(tks) >= 2:
            extra_plans = len(tks) - 1
            total_multi_ticket_extra += extra_plans
            leader = cinfo["leader"]
            team_name = cinfo["teamName"]
            all_tw = sorted({t for v in tks.values() for t in v["towers"]})
            tw_str = "、".join(all_tw) if all_tw else "未标塔号"
            tk_list = sorted(tks.keys())
            tk_shorts = [t[-9:] if len(t) > 12 else t for t in tk_list]
            part_descs = []
            for tno in tk_list:
                v = tks[tno]
                t_tw = "、".join(sorted(v["towers"])) or "未标塔号"
                t_pr = "/".join(dict.fromkeys(v["procs"]))
                t_s = tno[-9:] if len(tno) > 12 else tno
                part_descs.append(f"票{t_s}({t_tw}:{t_pr})")
            batches_str = " + ".join(part_descs)
            short_msg = f"一卡多票：1 张卡内含 {len(tks)} 个不同票号[{batches_str}]，已拆算为 {len(tks)} 条真实计划"
            rec = {
                "kind": "multi_ticket_card",
                "leader": leader,
                "teamName": team_name,
                "towers": tw_str,
                "ticketNo": " / ".join(tk_list),
                "ticketShort": " / ".join(tk_shorts),
                "cardCount": len(tks),
                "extraCards": extra_plans,
                "batches": batches_str,
                "msg": short_msg,
            }
            merged_splits.append(rec)
            merged_by_leader.setdefault(leader, []).append(short_msg)

    raw_card_count = len(active_cards)
    merged_plan_count = max(0, raw_card_count - total_extra_cards + total_multi_ticket_extra)

    for (leader, tw), cdict in tower_cards.items():
        if len(cdict) >= 2:
            tset = tower_tickets.get((leader, tw), set())
            # 只要作业票号完全一致（len(tset) == 1），即使分多批补报也当作同一条计划放行；
            # 若票号不一致（len(tset) >= 2），由下方 ticket_mismatch_by_lt 统一拦截提示；仅无票号时仍报拆单
            if len(tset) == 0:
                batches = " / ".join(v["batch"] for v in cdict.values())
                msg = f"同基础拆单：塔号「{tw}」拆成 {len(cdict)} 条日计划提报(批次 {batches})，应合并为一条"
                split_by_lt[(leader, tw)] = {"cardCount": len(cdict), "batches": batches, "msg": msg}
                by_leader.setdefault(leader, []).append(msg)

    for (leader, tw), tset in tower_tickets.items():
        if len(tset) >= 2:
            t_list = sorted(tset)
            t_short = " / ".join(t[-9:] if len(t) > 12 else t for t in t_list)
            msg = f"同基础票号不一致：塔号「{tw}」关联了 {len(t_list)} 个不同作业票({t_short})，次日将变成多个票"
            ticket_mismatch_by_lt[(leader, tw)] = {"tickets": t_list, "msg": msg}
            by_leader.setdefault(leader, []).append(msg)

    for (leader, tw, proc_key), cnt in proc_occ.items():
        if cnt >= 2:
            msg = f"重复提报：塔号「{tw}」工序「{proc_key}」重复报了 {cnt} 次"
            dup_by_ltp[(leader, tw, proc_key)] = {"count": cnt, "msg": msg}
            by_leader.setdefault(leader, []).append(msg)

    return {
        "split_by_leader_tower": split_by_lt,
        "ticket_mismatch_by_lt": ticket_mismatch_by_lt,
        "dup_by_leader_tower_proc": dup_by_ltp,
        "by_leader": {k: list(dict.fromkeys(v)) for k, v in by_leader.items()},
        "rawCardCount": raw_card_count,
        "mergedPlanCount": merged_plan_count,
        "splitCardDiff": total_extra_cards,
        "multiTicketExtra": total_multi_ticket_extra,
        "mergedSplits": merged_splits,
        "mergedByLeader": merged_by_leader,
    }


def check_missing_plans(
    all_cards: list,
    eval_results: list,
    plan_data: dict,
    target_work_date: str = "",
    anomalies: dict = None,
    optional_transport: bool = True,
) -> dict:
    """
    对比《明日施工计划》表格与 e基建2.0 当日全部日计划卡片（含已审批+待审批），
    精准核实：
      1. 哪些班组完全未报计划（整组未报）；
      2. 哪些已报班组漏报了分项工序或塔号（已报-漏报分项）；
      3. 哪些已报班组把同一基础拆成了多条日计划或重复提报（已报-同基础拆单）。
    """
    anomalies = anomalies if anomalies is not None else analyze_card_anomalies(all_cards, target_work_date=target_work_date)

    # 统计系统中每个负责人的逐条风险行（保留每行的塔号/工序/待审态，支持按表格计划行独立拆分核查）
    sys_by_leader = {}
    for card in (all_cards or []):
        leader = str(card.get("teamPerson") or "").strip() or extract_person_name(card.get("teamName") or "")
        if not leader:
            continue
        info = sys_by_leader.setdefault(leader, {
            "teamName": str(card.get("teamName") or ""),
            "rows": [],
            "totalRows": 0,
            "pendingRows": 0,
            "approvedRows": 0,
            "towers": set(),
            "procClusters": set(),
            "procRaws": [],
        })
        for tk in (card.get("dailyTicketList") or []):
            tk_no_parent = str(tk.get("ticketNo") or "").strip()
            for rk in (tk.get("dailyRiskList") or []):
                pdate = str(rk.get("plannedStartDate") or "")[:10]
                if target_work_date and pdate and pdate != target_work_date:
                    continue
                row_towers = extract_towers(rk.get("workSiteName") or "")
                proc_raw = str(rk.get("workProcedure") or "").strip()
                row_clusters = set(extract_procedure_clusters(proc_raw))
                is_pend = str(rk.get("isHaveApproveButton")) == "1"
                info["rows"].append({
                    "towers": row_towers,
                    "procRaw": proc_raw,
                    "procClusters": row_clusters,
                    "isPending": is_pend,
                    "ticketNo": str(rk.get("ticketNo") or tk_no_parent or "").strip(),
                })
                info["totalRows"] += 1
                info["towers"] |= row_towers
                info["procRaws"].append(proc_raw)
                info["procClusters"].update(row_clusters)
                if is_pend:
                    info["pendingRows"] += 1
                else:
                    info["approvedRows"] += 1

    # 结合本次刚执行的审批结果（按 (leader, 塔号集合) 精确追踪已通过数量）
    just_approved_leaders = {}
    for r in (eval_results or []):
        er = str(r.get("execResult") or "")
        if "通过" in er and "预演" not in er and "失败" not in er:
            just_approved_leaders[r["leader"]] = just_approved_leaders.get(r["leader"], 0) + 1

    missing_teams = []
    incomplete_teams = []
    all_plan_status = []
    leader_issue_map = {}

    # 按《明日施工计划》表格的每一行独立核查（同一负责人在表格里占两行即视为两条独立计划，绝不合并吞掉！）
    plan_rows_all = (plan_data or {}).get("rows") or []
    if not plan_rows_all:
        for _ld, _prs in (plan_data or {}).get("by_leader", {}).items():
            plan_rows_all.extend(_prs)

    # 统计每个负责人在表格里出现了几次，便于给多行计划标出「计划1/计划2」
    leader_row_totals = {}
    for pr in plan_rows_all:
        ld = pr.get("leader") or ""
        if ld:
            leader_row_totals[ld] = leader_row_totals.get(ld, 0) + 1
    leader_row_seen = {}

    for pr in plan_rows_all:
        leader = pr.get("leader") or ""
        if not leader:
            continue
        leader_row_seen[leader] = leader_row_seen.get(leader, 0) + 1
        row_seq_tag = f"（计划{leader_row_seen[leader]}）" if leader_row_totals.get(leader, 0) > 1 else ""

        plan_towers = sorted(pr.get("towers") or [])
        plan_towers_set = set(plan_towers)
        plan_content = pr.get("content") or ""
        expected_procs = list(dict.fromkeys(extract_procedure_clusters(plan_content)))
        if optional_transport:
            req_procs = [p for p in expected_procs if p not in OPTIONAL_PROCEDURE_CLUSTERS]
            required_procs = req_procs if req_procs else expected_procs
        else:
            required_procs = expected_procs

        sys_info = sys_by_leader.get(leader)
        # 仅匹配与本计划行塔号有交集的系统风险行（若本行无塔号或单行班组则匹配该负责人全部行）
        matched_rows = []
        if sys_info and sys_info["rows"]:
            if leader_row_totals.get(leader, 0) > 1 and plan_towers_set:
                matched_rows = [sr for sr in sys_info["rows"] if (sr["towers"] & plan_towers_set)]
            else:
                matched_rows = list(sys_info["rows"])

        if not matched_rows:
            rec = {
                "leader": leader + row_seq_tag,
                "leaderRaw": leader,
                "phone": pr.get("phone", ""),
                "teamRaw": pr.get("teamRaw", ""),
                "unit": pr.get("unit", ""),
                "towers": "、".join(plan_towers),
                "content": plan_content,
                "status": "未报计划",
                "level": "miss",
                "sysRows": 0,
                "missingProcs": required_procs,
                "missingTowers": plan_towers,
                "splitMsgs": [],
                "issueDetail": "该条施工计划尚未提报" if row_seq_tag else "整组尚未提报日计划",
            }
            missing_teams.append(rec)
            all_plan_status.append(rec)
        else:
            m_towers = set()
            m_procs = set()
            m_pend = 0
            for sr in matched_rows:
                m_towers |= sr["towers"]
                m_procs |= sr["procClusters"]
                if sr["isPending"]:
                    m_pend += 1

            missing_procs = [p for p in required_procs if p not in m_procs]
            missing_towers = [t for t in plan_towers if t not in m_towers]
            # 仅挂载与本计划行塔号相关的拆单/票号异常
            all_split_msgs = anomalies.get("by_leader", {}).get(leader, [])
            if leader_row_totals.get(leader, 0) > 1 and plan_towers_set:
                split_msgs = [m for m in all_split_msgs if any(tw in m for tw in plan_towers_set)]
            else:
                split_msgs = list(all_split_msgs)

            issue_parts = []
            if missing_procs:
                issue_parts.append("缺工序：" + "、".join(missing_procs))
            if missing_towers:
                issue_parts.append("缺塔号：" + "、".join(missing_towers))
            if split_msgs:
                issue_parts.extend(split_msgs)

            rem_pending = max(0, m_pend - just_approved_leaders.get(leader, 0))
            if issue_parts:
                has_miss = bool(missing_procs or missing_towers)
                has_split = bool(split_msgs)
                if has_miss and has_split:
                    status = "已报-漏项且异常"
                elif has_split:
                    status = "已报-拆单/票号异常"
                else:
                    status = "已报-漏报分项"
                level = "warn"
                issue_detail = "；".join(issue_parts)
                prev_issue = leader_issue_map.get(leader)
                if prev_issue:
                    prev_issue["missingProcs"] = list(dict.fromkeys(prev_issue["missingProcs"] + missing_procs))
                    prev_issue["missingTowers"] = list(dict.fromkeys(prev_issue["missingTowers"] + missing_towers))
                    prev_issue["splitMsgs"] = list(dict.fromkeys(prev_issue["splitMsgs"] + split_msgs))
                    prev_issue["issueDetail"] = prev_issue["issueDetail"] + "；" + issue_detail
                else:
                    leader_issue_map[leader] = {
                        "missingProcs": missing_procs,
                        "missingTowers": missing_towers,
                        "splitMsgs": split_msgs,
                        "issueDetail": issue_detail,
                    }
            else:
                status = "已齐报-已审批" if rem_pending == 0 else f"已齐报-待审批({rem_pending}条)"
                level = "done"
                m_notes = (anomalies.get("mergedByLeader") or {}).get(leader, [])
                issue_detail = ("塔号与分项工序已报齐 | ℹ" + "；".join(m_notes)) if m_notes else "塔号与分项工序已报齐"

            rec = {
                "leader": leader + row_seq_tag,
                "leaderRaw": leader,
                "phone": pr.get("phone", ""),
                "teamRaw": pr.get("teamRaw", ""),
                "unit": pr.get("unit", ""),
                "towers": "、".join(plan_towers),
                "content": plan_content,
                "status": status,
                "level": level,
                "sysRows": len(matched_rows),
                "missingProcs": missing_procs,
                "missingTowers": missing_towers,
                "splitMsgs": split_msgs,
                "issueDetail": issue_detail,
            }
            if level == "warn":
                incomplete_teams.append(rec)
            all_plan_status.append(rec)

    return {
        "totalPlanTeams": len(all_plan_status),
        "reportedTeams": len(all_plan_status) - len(missing_teams),
        "missingCount": len(missing_teams),
        "incompleteCount": len(incomplete_teams),
        "completeCount": len(all_plan_status) - len(missing_teams) - len(incomplete_teams),
        "missingTeams": missing_teams,
        "incompleteTeams": incomplete_teams,
        "allPlanStatus": all_plan_status,
        "leaderIssueMap": leader_issue_map,
        "rawCardCount": anomalies.get("rawCardCount", 0),
        "mergedPlanCount": anomalies.get("mergedPlanCount", 0),
        "splitCardDiff": anomalies.get("splitCardDiff", 0),
        "multiTicketExtra": anomalies.get("multiTicketExtra", 0),
        "mergedSplits": anomalies.get("mergedSplits") or [],
    }


def build_missing_brief(missing_info: dict, apply_date: str, target_date: str) -> str:
    """生成可直接粘贴到工作群的「未报 / 漏项 / 拆单日计划催报名单（含同票合并与一卡多票真实计划数对账）」。"""
    miss = missing_info.get("missingTeams") or []
    inc = missing_info.get("incompleteTeams") or []
    msplits = missing_info.get("mergedSplits") or []
    raw_c = missing_info.get("rawCardCount", 0)
    mrg_c = missing_info.get("mergedPlanCount", 0)
    diff_c = missing_info.get("splitCardDiff", 0)
    multi_c = missing_info.get("multiTicketExtra", 0)
    diff_parts = []
    if diff_c > 0:
        diff_parts.append(f"同票拆多卡 -{diff_c} 条")
    if multi_c > 0:
        diff_parts.append(f"一卡含多票 +{multi_c} 条")
    reconcile_txt = (
        f"系统卡片 {raw_c} 张 → 真实计划 {mrg_c} 条（{'，'.join(diff_parts)}）"
        if diff_parts
        else f"系统卡片 {raw_c} 张 → 真实计划 {mrg_c} 条（无拆卡/合卡误差）"
    )
    lines = [
        f"【e基建2.0 明日({target_date})日计划核查与数量对账】",
        f"核查时间：{apply_date} | 计划班组 {missing_info['totalPlanTeams']} 个：已齐报 {missing_info.get('completeCount', 0)} 个，漏项/异常 {len(inc)} 个，未报 {len(miss)} 个",
        f"数量对账：{reconcile_txt}",
    ]
    if not miss and not inc and not msplits:
        lines.append("全部计划施工班组日计划均已报齐且无拆单异常！")
        return "\n".join(lines)

    if inc:
        lines.append("")
        lines.append("一、已提报但存在漏项/票号异常的班组（请及时补报或核实）：")
        for idx, m in enumerate(inc, 1):
            tel = f"（{m['phone']}）" if m.get("phone") else ""
            unit = f"[{m['unit']}] " if m.get("unit") else ""
            lines.append(f"{idx}. {unit}{m['leader']}{tel} -> {m['issueDetail']}")

    if miss:
        lines.append("")
        lines.append("二、尚未在 e基建2.0 提报日计划的班组（请尽快提报）：")
        for idx, m in enumerate(miss, 1):
            tel = f"（{m['phone']}）" if m.get("phone") else ""
            unit = f"[{m['unit']}] " if m.get("unit") else ""
            tw = f" 塔号:{m['towers']}" if m.get("towers") else ""
            lines.append(f"{idx}. {unit}{m['leader']}{tel}{tw}")

    if msplits:
        lines.append("")
        lines.append(f"三、同票分批提报对账说明（共 {len(msplits)} 处，票号一致已合并计为 1 条，不拦截审批）：")
        for idx, sp in enumerate(msplits, 1):
            lines.append(
                f"{idx}. {sp['leader']}（塔号:{sp['towers']}，票号:{sp['ticketShort']}）拆成了 {sp['cardCount']} 条提报：{sp['batches']}"
            )
    return "\n".join(lines)


def build_reject_reason(team_name: str, leader: str, reject_items: list, prefix: str = "") -> str:
    """
    生成贴合现场审批习惯的自然口语化退回原因，覆盖四大高频场景：
      1. 报成了当日计划；2. 报成了跨天计划；3. 计划表中没有该工序；4. 少报了工序（人力车辆运输除外）。
    """
    label = (f"{leader}班组" if leader and "班" not in leader else (leader or team_name or "该班组"))
    parts = []
    seen = set()

    def _add(txt: str):
        if txt and txt not in seen:
            seen.add(txt)
            parts.append(txt)

    for it in (reject_items or []):
        for r in (it.get("reasons") or []):
            if "计划类型为" in r:
                _add("报成了当日计划（要求报次日计划）")
            elif "跨天计划为" in r:
                _add("报成了跨天计划（要求非跨天计划）")
            elif "计划表中无此工序" in r or "工序不符" in r:
                proc = str(it.get("procedure") or "").strip()[:24]
                _add(f"计划表中没有「{proc}」这条工序，请核实为何提报")
            elif "班组漏报分项" in r:
                _add(r.replace("班组漏报分项", "少报了工序/塔号").replace("，已按规则暂停通过", "（人力车辆运输除外）"))
            else:
                _add(r)

    body = "；".join(parts) if parts else "与明日施工计划不符"
    return f"{prefix}{label}：{body}"


def evaluate_risk_item(
    card: dict,
    risk: dict,
    plan_data: dict,
    cfg: RuleConfig,
    anomalies: dict = None,
    team_missing_map: dict = None,
) -> dict:
    """
    对单条待审批日计划风险行执行全规则核对。
    返回：{
      "pass": bool,
      "action": "approve" | "skip" | "reject",
      "reasons": [str, ...],
      "matchNotes": [str, ...],
      "leader": str,
      "tower": str,
      "procedure": str,
      "planType": str,
      "overnight": str,
      "plannedDate": str,
      "riskLevel": int,
    }
    """
    leader = str(card.get("teamPerson") or "").strip() or extract_person_name(card.get("teamName") or "")
    add_flag = card.get("additionalPlanFlag")
    plan_type = "次日" if str(add_flag) in ("0", "None", "") else "当日/补充"
    overnight_flag = risk.get("workOvernightFlag")
    overnight_str = "否" if str(overnight_flag) in ("0", "None", "") else "是"
    planned_date = str(risk.get("plannedStartDate") or "").strip()[:10]
    tower_raw = str(risk.get("workSiteName") or "").strip()
    sys_towers = extract_towers(tower_raw)
    procedure = str(risk.get("workProcedure") or "").strip()
    risk_level = int(risk.get("riskLevel") or 5)
    can_approve = str(risk.get("isHaveApproveButton")) == "1"

    reasons = []
    notes = []

    if not can_approve:
        reasons.append("当前账号无审批按钮/非待审批状态")

    # 1. 计划类型必须是次日
    if cfg.require_next_day_plan and str(add_flag) != "0":
        reasons.append(f"计划类型为「{plan_type}」（要求：次日）")
    else:
        notes.append(f"计划类型:{plan_type}✓")

    # 2. 跨天计划必须是「否」
    if cfg.require_not_overnight and str(overnight_flag) not in ("0", "None", ""):
        reasons.append("跨天计划为「是」（要求：否）")
    else:
        notes.append("跨天:否✓")

    # 3. 计划作业日期
    if cfg.check_planned_date and cfg.target_work_date and planned_date != cfg.target_work_date:
        reasons.append(f"计划作业时间「{planned_date}」≠ 目标日期「{cfg.target_work_date}」")
    elif planned_date:
        notes.append(f"日期:{planned_date}✓")

    # 4. 风险等级门槛（如 min_risk_level_auto=3 表示 1/2 级高风险不自动放行）
    if risk_level < cfg.min_risk_level_auto:
        reasons.append(f"风险等级为 {risk_level} 级（高于自动通过上限 {cfg.min_risk_level_auto} 级）")

    # 5. 黑名单拦截
    if leader in (cfg.leader_blacklist or []):
        reasons.append(f"负责人「{leader}」在拦截黑名单中")

    # 6. 与《明日施工计划》表格比对
    in_whitelist = leader in (cfg.leader_whitelist or [])
    if in_whitelist:
        notes.append("白名单免检表项✓")
    else:
        plan_rows = (plan_data or {}).get("by_leader", {}).get(leader, [])
        if cfg.check_leader and not plan_rows:
            reasons.append(f"负责人「{leader}」不在《明日施工计划》表中")
        elif plan_rows:
            notes.append(f"负责人:{leader}✓")
            # 合并该负责人在表格中的全部塔号与施工内容
            plan_towers = set()
            all_contents = []
            for pr in plan_rows:
                plan_towers |= pr["towersSet"]
                all_contents.append(pr["content"])
            merged_content = "；".join(all_contents)

            # 6a. 塔号核对
            if cfg.check_tower and sys_towers:
                missing_t = sys_towers - plan_towers
                if missing_t:
                    reasons.append(f"作业部位「{tower_raw}」不在计划塔号「{'、'.join(sorted(plan_towers)) or '无'}」中")
                else:
                    notes.append(f"塔号:{tower_raw}✓")

            # 6b. 工序模糊核对
            if cfg.check_procedure:
                ok_p, p_reason = fuzzy_match_procedure(
                    procedure, merged_content, optional_transport=cfg.optional_transport
                )
                if not ok_p:
                    reasons.append(p_reason)
                else:
                    notes.append(p_reason + "✓")

    # 7. 同基础拆单 / 作业票号不一致 / 同工序重复提报检测
    if cfg.check_split_cards and anomalies:
        tw_list = sorted(sys_towers) or ([tower_raw] if tower_raw else [])
        p_clusters = extract_procedure_clusters(procedure)
        proc_key = p_clusters[0] if p_clusters else _norm_text(procedure)[:16]
        for tw in tw_list:
            sp_info = (anomalies.get("split_by_leader_tower") or {}).get((leader, tw))
            if sp_info and sp_info["msg"] not in reasons:
                reasons.append(sp_info["msg"])
            tk_info = (anomalies.get("ticket_mismatch_by_lt") or {}).get((leader, tw))
            if tk_info and tk_info["msg"] not in reasons:
                reasons.append(tk_info["msg"])
            dup_info = (anomalies.get("dup_by_leader_tower_proc") or {}).get((leader, tw, proc_key))
            if dup_info and dup_info["msg"] not in reasons:
                reasons.append(dup_info["msg"])

    # 8. 班组漏报分项提示 / 可选拦截
    if team_missing_map and leader in team_missing_map:
        t_iss = team_missing_map[leader]
        miss_parts = []
        if t_iss.get("missingProcs"):
            miss_parts.append("缺工序：" + "、".join(t_iss["missingProcs"]))
        if t_iss.get("missingTowers"):
            miss_parts.append("缺塔号：" + "、".join(t_iss["missingTowers"]))
        if miss_parts:
            miss_txt = "；".join(miss_parts)
            if cfg.block_incomplete_team:
                reasons.append(f"班组漏报分项({miss_txt})，已按规则暂停通过")
            else:
                notes.append(f"⚠提示：该班组尚漏报({miss_txt})")

    passed = len(reasons) == 0
    if passed:
        action = "approve"
    elif not can_approve:
        action = "skip"
    else:
        action = "reject" if cfg.fail_action == "reject" else "skip"

    return {
        "pass": passed,
        "action": action,
        "canApprove": can_approve,
        "reasons": reasons,
        "matchNotes": notes,
        "leader": leader,
        "teamName": str(card.get("teamName") or ""),
        "batchNo": str(card.get("batchNo") or ""),
        "dailyId": str(card.get("id") or ""),
        "dailyRelaId": str(risk.get("dailyRelaId") or ""),
        "auditHierarchy": str(risk.get("auditHierarchy") or "02"),
        "ticketNo": str(risk.get("ticketNo") or ""),
        "tower": tower_raw,
        "procedure": procedure,
        "planType": plan_type,
        "overnight": overnight_str,
        "plannedDate": planned_date,
        "riskLevel": risk_level,
        "statusDesc": str(risk.get("auditHierarchyDesc") or "").strip(),
    }
