# -*- coding: utf-8 -*-
"""
班组人员「每日异动雷达」核心对比与合规体检引擎
============================================
支持六大维度检测：
  1. 班组增减（新增班组 / 移除或解散班组）
  2. 人员进出与岗位变更（按班组维度精准追踪）
  3. 关键岗位变动预警（班组负责人 / 安全员 / 技术员 / 副班长）
  4. 重复挂靠排查（同一人同时挂靠在多个班组）
  5. 班组合规体检（缺负责人 / 缺安全员 / 缺技术员 / 未绑布控球）
  6. 人数核对异常（系统人数 menberNum ≠ 实际人员数）
"""
from collections import defaultdict
import time

KEY_POSTS = ("班组负责人", "班组安全员", "班组技术员", "副班长")
REQUIRED_POSTS = ("班组负责人", "班组安全员", "班组技术员")


def _t(v) -> str:
    return "" if v is None else str(v).strip()


def _person_key(m: dict) -> str:
    """生成人员唯一标识：优先用 姓名+身份证号，其次 姓名+手机号，最后 姓名。"""
    name = _t(m.get("name"))
    idc = _t(m.get("idCard"))
    phone = _t(m.get("phone"))
    if idc:
        return f"{name}|{idc}"
    if phone:
        return f"{name}|{phone}"
    return name


def _team_label(t: dict) -> str:
    sec = _t(t.get("biddingSectionName"))
    name = _t(t.get("workingTeamName"))
    return f"[{sec}] {name}" if sec else name


def analyze_diff(old_teams: list, new_teams: list, old_label: str = "上次快照", new_label: str = "本次扫描") -> dict:
    """对比两份班组快照，并对新快照进行全量合规体检。"""
    old_map = {_t(t.get("id")) or _team_label(t): t for t in (old_teams or [])}
    new_map = {_t(t.get("id")) or _team_label(t): t for t in (new_teams or [])}

    added_teams = []
    removed_teams = []
    member_added = []
    member_removed = []
    post_changed = []
    key_post_alerts = []

    # 1. 班组增减
    for tid, t in new_map.items():
        if tid not in old_map:
            members = t.get("members") or []
            added_teams.append({
                "id": tid,
                "section": _t(t.get("biddingSectionName")),
                "teamName": _t(t.get("workingTeamName")),
                "unit": _t(t.get("subcontractUnitName")),
                "leader": _t(t.get("leader")),
                "count": len(members),
            })

    for tid, t in old_map.items():
        if tid not in new_map:
            members = t.get("members") or []
            removed_teams.append({
                "id": tid,
                "section": _t(t.get("biddingSectionName")),
                "teamName": _t(t.get("workingTeamName")),
                "unit": _t(t.get("subcontractUnitName")),
                "leader": _t(t.get("leader")),
                "count": len(members),
            })

    # 2. 共同班组内的人员进出 & 岗位变更
    for tid, nt in new_map.items():
        if tid not in old_map:
            continue
        ot = old_map[tid]
        sec = _t(nt.get("biddingSectionName"))
        tname = _t(nt.get("workingTeamName"))
        unit = _t(nt.get("subcontractUnitName"))

        om_map = {_person_key(m): m for m in (ot.get("members") or []) if _t(m.get("name"))}
        nm_map = {_person_key(m): m for m in (nt.get("members") or []) if _t(m.get("name"))}

        for pk, m in nm_map.items():
            if pk not in om_map:
                post = _t(m.get("post"))
                rec = {
                    "type": "新增",
                    "section": sec,
                    "teamName": tname,
                    "unit": unit,
                    "name": _t(m.get("name")),
                    "post": post,
                    "phone": _t(m.get("phone")),
                    "idCard": _t(m.get("idCard")),
                    "attr": _t(m.get("attr")),
                    "isKeyPost": post in KEY_POSTS,
                }
                member_added.append(rec)
                if rec["isKeyPost"]:
                    key_post_alerts.append({
                        "section": sec,
                        "teamName": tname,
                        "change": f"新增{post}",
                        "detail": f"{rec['name']}（{rec['phone'] or '无电话'}）",
                    })

        for pk, m in om_map.items():
            if pk not in nm_map:
                post = _t(m.get("post"))
                rec = {
                    "type": "移出",
                    "section": sec,
                    "teamName": tname,
                    "unit": unit,
                    "name": _t(m.get("name")),
                    "post": post,
                    "phone": _t(m.get("phone")),
                    "idCard": _t(m.get("idCard")),
                    "attr": _t(m.get("attr")),
                    "isKeyPost": post in KEY_POSTS,
                }
                member_removed.append(rec)
                if rec["isKeyPost"]:
                    key_post_alerts.append({
                        "section": sec,
                        "teamName": tname,
                        "change": f"移出{post}",
                        "detail": f"{rec['name']}（{rec['phone'] or '无电话'}）",
                    })

        for pk in set(om_map.keys()) & set(nm_map.keys()):
            op = _t(om_map[pk].get("post"))
            np = _t(nm_map[pk].get("post"))
            if op != np:
                m = nm_map[pk]
                rec = {
                    "section": sec,
                    "teamName": tname,
                    "name": _t(m.get("name")),
                    "oldPost": op or "（空）",
                    "newPost": np or "（空）",
                    "phone": _t(m.get("phone")),
                    "isKeyPost": (op in KEY_POSTS) or (np in KEY_POSTS),
                }
                post_changed.append(rec)
                if rec["isKeyPost"]:
                    key_post_alerts.append({
                        "section": sec,
                        "teamName": tname,
                        "change": "关键岗位变更",
                        "detail": f"{rec['name']}：{rec['oldPost']} → {rec['newPost']}",
                    })

    # 3. 对新快照做全量体检：一人多班（重复挂靠）
    person_teams = defaultdict(list)
    for t in (new_teams or []):
        sec = _t(t.get("biddingSectionName"))
        tname = _t(t.get("workingTeamName"))
        for m in (t.get("members") or []):
            name = _t(m.get("name"))
            if not name:
                continue
            pk = _person_key(m)
            person_teams[pk].append({
                "name": name,
                "idCard": _t(m.get("idCard")),
                "phone": _t(m.get("phone")),
                "section": sec,
                "teamName": tname,
                "post": _t(m.get("post")),
            })

    multi_team_persons = []
    for pk, entries in person_teams.items():
        distinct_teams = {f"{e['section']}|{e['teamName']}" for e in entries}
        if len(distinct_teams) > 1:
            e0 = entries[0]
            multi_team_persons.append({
                "name": e0["name"],
                "idCard": e0["idCard"],
                "phone": e0["phone"],
                "teamCount": len(distinct_teams),
                "teamsDesc": "；".join(f"{e['teamName']}({e['post'] or '无岗位'})" for e in entries),
                "entries": entries,
            })
    multi_team_persons.sort(key=lambda x: (-x["teamCount"], x["name"]))

    # 4. 合规体检（缺关键岗 / 人数不符 / 未绑布控球）
    compliance_issues = []
    for t in (new_teams or []):
        sec = _t(t.get("biddingSectionName"))
        tname = _t(t.get("workingTeamName"))
        unit = _t(t.get("subcontractUnitName"))
        members = t.get("members") or []
        posts = {_t(m.get("post")) for m in members}
        sys_num = t.get("menberNum")
        actual_num = len(members)
        balls = t.get("ball") or []

        issues = []
        missing_posts = [p for p in REQUIRED_POSTS if p not in posts]
        if missing_posts:
            issues.append("缺少" + "、".join(missing_posts))
        if sys_num is not None and str(sys_num).isdigit() and int(sys_num) != actual_num:
            issues.append(f"人数不符(系统{sys_num}人/实抓{actual_num}人)")
        if not balls:
            issues.append("未绑定布控球")

        if issues:
            compliance_issues.append({
                "section": sec,
                "teamName": tname,
                "unit": unit,
                "leader": _t(t.get("leader")),
                "sysNum": sys_num if sys_num is not None else "",
                "actualNum": actual_num,
                "issues": "；".join(issues),
                "severity": "高" if missing_posts else "中",
            })

    old_total_m = sum(len(t.get("members") or []) for t in (old_teams or []))
    new_total_m = sum(len(t.get("members") or []) for t in (new_teams or []))

    return {
        "generatedAt": time.strftime("%Y-%m-%d %H:%M:%S"),
        "oldLabel": old_label,
        "newLabel": new_label,
        "summary": {
            "oldTeams": len(old_teams or []),
            "newTeams": len(new_teams or []),
            "teamDelta": len(new_teams or []) - len(old_teams or []),
            "oldMembers": old_total_m,
            "newMembers": new_total_m,
            "memberDelta": new_total_m - old_total_m,
            "addedTeams": len(added_teams),
            "removedTeams": len(removed_teams),
            "memberAdded": len(member_added),
            "memberRemoved": len(member_removed),
            "postChanged": len(post_changed),
            "keyPostAlerts": len(key_post_alerts),
            "multiTeamPersons": len(multi_team_persons),
            "complianceIssues": len(compliance_issues),
        },
        "addedTeams": added_teams,
        "removedTeams": removed_teams,
        "memberAdded": member_added,
        "memberRemoved": member_removed,
        "postChanged": post_changed,
        "keyPostAlerts": key_post_alerts,
        "multiTeamPersons": multi_team_persons,
        "complianceIssues": compliance_issues,
    }


def build_chat_brief(report: dict) -> str:
    """生成可直接粘贴到微信/钉钉工作群的纯文本每日异动播报。"""
    s = report["summary"]
    lines = [
        f"【e基建2.0 班组人员异动日报】{report['generatedAt']}",
        f"对比基准：{report['oldLabel']} → {report['newLabel']}",
        f"当前规模：{s['newTeams']} 个班组（{s['teamDelta']:+d}） / {s['newMembers']} 人（{s['memberDelta']:+d}）",
        "",
        "一、核心异动概览",
        f"· 班组增减：新增 {s['addedTeams']} 个 / 移出 {s['removedTeams']} 个",
        f"· 人员进出：新增 {s['memberAdded']} 人 / 移出 {s['memberRemoved']} 人 / 岗位变更 {s['postChanged']} 人",
        f"· 关键岗位预警：{s['keyPostAlerts']} 条",
        f"· 一人多班排查：{s['multiTeamPersons']} 人",
        f"· 合规体检异常：{s['complianceIssues']} 个班组",
    ]

    if report["keyPostAlerts"]:
        lines.append("")
        lines.append("二、关键岗位变动预警（重点关注）")
        for a in report["keyPostAlerts"][:15]:
            lines.append(f"· [{a['teamName']}] {a['change']}：{a['detail']}")

    if report["addedTeams"] or report["removedTeams"]:
        lines.append("")
        lines.append("三、班组增减明细")
        for t in report["addedTeams"][:10]:
            lines.append(f"· [新增班组] {t['teamName']}（负责人：{t['leader'] or '-'}，{t['count']}人）")
        for t in report["removedTeams"][:10]:
            lines.append(f"· [移出班组] {t['teamName']}（原负责人：{t['leader'] or '-'}，原{t['count']}人）")

    if report["multiTeamPersons"]:
        lines.append("")
        lines.append("四、一人多班（重复挂靠）名单")
        for p in report["multiTeamPersons"][:15]:
            lines.append(f"· {p['name']}（{p['teamCount']}个班组）：{p['teamsDesc']}")

    if report["complianceIssues"]:
        lines.append("")
        lines.append("五、合规体检异常（前 15 条）")
        for c in report["complianceIssues"][:15]:
            lines.append(f"· [{c['teamName']}] {c['issues']}")

    if (
        not report["keyPostAlerts"]
        and not report["addedTeams"]
        and not report["removedTeams"]
        and not report["memberAdded"]
        and not report["memberRemoved"]
        and not report["postChanged"]
    ):
        lines.append("")
        lines.append("今日班组与人员无变动，一切平稳。")

    return "\n".join(lines)
