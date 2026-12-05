# -*- coding: utf-8 -*-
"""
e基建2.0 日计划全自动审批核心引擎（全接口极速版）
==============================================
特性：
  1. 通过加密接口 POST /v1/taskDaily/list 秒级拉取指定提报日期的全部待审批日计划；
  2. 结合《明日施工计划》表格与自定义变量逐条核对（支持输电工序模糊识别）；
  3. 审批动作 100% 走平台原生加密接口（queryDeptUnitList 自动获取监理项目部 + /v1/taskDaily/approve 批量通过/退回），
     无需跳页、无需勾选复选框、无需弹窗脚本，不受分页限制，秒级完成；
  4. 每次运行自动生成 HTML 核对报告 + Excel 审批台账。
"""
import datetime
import json
import time
from pathlib import Path

import sgcc_env
from sgcc_core import EjiJian, log
from plan_matcher import (
    RuleConfig,
    analyze_card_anomalies,
    build_missing_brief,
    build_reject_reason,
    check_missing_plans,
    evaluate_risk_item,
    load_plan_table,
)
from plan_report import export_approval_excel, export_approval_html

DEFAULT_SINGLE_PRJ = "YOUR_PROJECT_CODE"
DEFAULT_BIDDING_SEC = "YOUR_BIDDING_SECTION"


def _default_project_codes() -> tuple:
    p = sgcc_env.data_dir() / "last_raw.json"
    if p.exists():
        try:
            teams = json.loads(p.read_text(encoding="utf-8-sig"))
            for t in teams or []:
                sp = t.get("singleProjectCode")
                bs = t.get("biddingSectionCode")
                if sp and bs:
                    return str(sp), str(bs)
        except Exception:
            pass
    return DEFAULT_SINGLE_PRJ, DEFAULT_BIDDING_SEC


def _call_approve_api(
    page,
    bidding_sec: str,
    items: list,
    action: str,
    reject_reason: str = "",
) -> tuple:
    """
    纯后端加密接口执行日计划批量通过 / 退回（不操作任何页面 DOM / 复选框 / 弹窗）：
      - 通过 (action="approve"):
          1. 根据 auditHierarchy 自动调用 /ebuild2-domain-security-work/v1/queryDeptUnitList 获取下一步监理项目部 (unitCode, deptType)；
          2. 直接调用 /ebuild2-domain-security-work/v1/taskDaily/approve (isApprove=1) 批量提交通过。
      - 退回 (action="reject"):
          直接调用 /ebuild2-domain-security-work/v1/taskDaily/approve (isApprove=2, approvalOpinion=reason) 批量退回。
    返回 (ok: bool, msg: str)。
    """
    daily_rela_ids = [str(it.get("dailyRelaId") or "").strip() for it in items if str(it.get("dailyRelaId") or "").strip()]
    if not daily_rela_ids:
        return False, "缺少 dailyRelaId，无法提交接口审批"

    audit_hierarchy = str(items[0].get("auditHierarchy") or "02").strip()
    is_approve = 1 if action == "approve" else 2

    res = page.evaluate(
        """async (args) => {
            // 1. 优先直接使用平台挂在 Vue.prototype.$fn 上的官方加密接口通道与解密存储读取器
            let vFn = null;
            let vStore = null;
            for (const el of document.querySelectorAll('*')) {
                if (el.__vue__ && el.__vue__.$fn) {
                    vFn = el.__vue__.$fn;
                    if (el.__vue__.$store) vStore = el.__vue__.$store;
                    break;
                }
            }

            const opt = { isEncrypt: true, hideErrorMsg: true, hideBizMsg: true, resType: 'undefine' };
            let postFn = (vFn && typeof vFn.postObj === 'function')
                ? ((u, d, o) => vFn.postObj(u, d, o))
                : ((typeof window.__dpPostFn === 'function') ? window.__dpPostFn : null);

            if (!postFn) {
                let wpReq = null;
                const id = '__dp_approve_' + Date.now() + '_' + Math.floor(Math.random() * 1000);
                window.webpackJsonp.push([[id], {[id]: (m, e, r) => { wpReq = r; }}, [[id]]]);
                for (const modId of Object.keys(wpReq.c)) {
                    const exp = wpReq.c[modId] && wpReq.c[modId].exports;
                    if (!exp || typeof exp !== 'object') continue;
                    for (const k of Object.keys(exp)) {
                        const fn = exp[k];
                        if (typeof fn !== 'function') continue;
                        const s = fn.toString();
                        if (s.includes('isEncrypt') && s.includes('hideErrorMsg') && s.includes('hideBizMsg')) {
                            try {
                                const probe = await fn('/ebuild2-agg-frame-workbench/v1/permission/common/getMyInfo', {}, opt);
                                if (probe && probe.success && probe.data) {
                                    postFn = fn;
                                    window.__dpPostFn = fn;
                                    break;
                                }
                            } catch (e) {}
                        }
                    }
                    if (postFn) break;
                }
            }
            if (!postFn) return { ok: false, msg: '未找到平台加密请求通道' };

            // 2. 通过平台官方解密方法读取明文 userInfo 与 projectObj
            const safeGet = (k) => {
                try { if (vFn && typeof vFn.getLocal === 'function') { const r = vFn.getLocal(k); if (r) return r; } } catch (e) {}
                try { if (vFn && typeof vFn.getStore === 'function') { const r = vFn.getStore(k); if (r) return r; } } catch (e) {}
                return null;
            };
            const userInfo = safeGet('userInfo') || (vFn && typeof vFn.getUserInfo === 'function' ? vFn.getUserInfo() : null) || {};
            const projectObj = safeGet('projectObj') || (vStore && vStore.state && vStore.state.projectObj) || {};
            let userId = (userInfo && userInfo.userId) || safeGet('userId') || '';
            let userName = (userInfo && userInfo.userName) || safeGet('userName') || '';
            let prjCode = (projectObj && projectObj.prjCode) || '';
            let huvFlag = (projectObj && projectObj.isUHV != null) ? (Number(projectObj.isUHV) === 1 ? 1 : 0) : 1;

            if (!userName) {
                try {
                    const me = await postFn('/ebuild2-agg-frame-workbench/v1/permission/common/getMyInfo', {}, opt);
                    if (me && me.success && me.data) {
                        userId = userId || me.data.userId || me.data.id || '';
                        userName = userName || me.data.userName || me.data.name || '';
                    }
                } catch (e) {}
            }
            if (!userId || !prjCode) {
                return { ok: false, msg: `缺少审批上下文(userId=${userId ? 'OK' : '空'}, prjCode=${prjCode ? 'OK' : '空'})` };
            }

            // 3. 若为通过(isApprove=1)，自动调用 queryDeptUnitList 获取监理项目部
            let unitCode = '';
            let deptType = -1;
            let deptName = '';
            if (args.isApprove === 1) {
                const hMap = { '01': 0, '02': 1, '03': 2, '04': 3, '05': 4 };
                const reqDeptType = (args.auditHierarchy in hMap) ? hMap[args.auditHierarchy] : 1;
                try {
                    const dr = await postFn('/ebuild2-domain-security-work/v1/queryDeptUnitList', {
                        biddingSectionCode: args.biddingSec,
                        deptType: reqDeptType,
                        extra: {},
                        uuid: '',
                    }, opt);
                    const list = (dr && dr.success && Array.isArray(dr.data)) ? dr.data : [];
                    if (list.length > 0) {
                        const chosen = list.find(d => (d.deptName || '').includes('监理')) || list[0];
                        unitCode = chosen.unitCode || '';
                        deptType = chosen.deptType != null ? chosen.deptType : -1;
                        deptName = chosen.deptName || '';
                    }
                } catch (e) {
                    return { ok: false, msg: '获取监理项目部接口异常: ' + String(e) };
                }
            }

            // 4. 分片调用 /ebuild2-domain-security-work/v1/taskDaily/approve（避免单次过大）
            const chunkSize = args.isApprove === 2 ? 2 : 10;
            const ids = args.dailyRelaIds;
            let doneCount = 0;
            for (let i = 0; i < ids.length; i += chunkSize) {
                const slice = ids.slice(i, i + chunkSize);
                const payload = args.isApprove === 1 ? {
                    approvalOpinion: '',
                    isApprove: 1,
                    dailyRelaIds: slice,
                    userId: userId,
                    userName: userName,
                    deptType: deptType,
                    unitCode: unitCode,
                    prjCode: prjCode,
                    huvFlag: huvFlag,
                } : {
                    approvalOpinion: args.rejectReason || '与明日施工计划不符',
                    isApprove: 2,
                    dailyRelaIds: slice,
                    userId: userId,
                    userName: userName,
                    huvFlag: huvFlag,
                };
                try {
                    const r = await postFn('/ebuild2-domain-security-work/v1/taskDaily/approve', payload, opt);
                    if (!r || !r.success) {
                        return {
                            ok: false,
                            msg: (r && (r.message || r.msg)) || '审批接口返回失败',
                            doneCount,
                        };
                    }
                    doneCount += slice.length;
                } catch (e) {
                    return { ok: false, msg: '调用审批接口异常: ' + String(e), doneCount };
                }
            }
            return { ok: true, doneCount, deptName, unitCode };
        }""",
        {
            "biddingSec": bidding_sec,
            "dailyRelaIds": daily_rela_ids,
            "auditHierarchy": audit_hierarchy,
            "isApprove": is_approve,
            "rejectReason": reject_reason,
        },
    )
    act_cn = "通过" if action == "approve" else "退回"
    if not res.get("ok"):
        return False, res.get("msg", f"接口{act_cn}失败")
    dept_hint = f" → {res['deptName'][:18]}" if res.get("deptName") else ""
    return True, f"接口已{act_cn} {res.get('doneCount', len(daily_rela_ids))} 条{dept_hint}"


def run_daily_plan_approval(
    plan_table_path,
    rule_cfg: RuleConfig,
    apply_date: str = "",
    out_dir=None,
    dry_run: bool = True,
    account: str = "",
    password: str = "",
    unit: str = "外部单位",
    browser_kind: str = "auto",
    on_progress=None,
) -> dict:
    """
    执行一次日计划拉取、核对与（可选）全自动审批。
    dry_run=True  -> 仅预演核对，不点击任何审批按钮；
    dry_run=False -> 全自动执行通过（以及若开启了自动退回，则执行退回）。
    """
    on_progress = on_progress or (lambda *a, **k: None)
    apply_date = apply_date or time.strftime("%Y-%m-%d")
    if not rule_cfg.target_work_date:
        dt = datetime.datetime.strptime(apply_date, "%Y-%m-%d")
        rule_cfg.target_work_date = (dt + datetime.timedelta(days=1)).strftime("%Y-%m-%d")

    out_dir = Path(out_dir) if out_dir else (sgcc_env.default_output_dir() / "日计划审批报告")
    out_dir.mkdir(parents=True, exist_ok=True)

    cfg_path = sgcc_env.data_dir() / "config.json"
    cfg = {}
    if cfg_path.exists():
        try:
            cfg = json.loads(cfg_path.read_text(encoding="utf-8-sig"))
        except Exception:
            cfg = {}
    account = account or cfg.get("account", "")
    password = password or cfg.get("password", "")
    unit = unit or cfg.get("unit", "外部单位")
    if not account or not password:
        raise RuntimeError("请先填写账号和密码。")

    on_progress("status", 5, "正在解析《明日施工计划》参考表格…")
    plan_data = load_plan_table(plan_table_path)
    log(f"已加载参考计划表：共 {len(plan_data['rows'])} 行，{len(plan_data['by_leader'])} 位班组负责人")

    single_prj, bidding_sec = _default_project_codes()

    on_progress("status", 15, "正在启动浏览器并登录 e基建2.0…")
    with EjiJian(account=account, password=password, unit=unit, headless=False, browser_kind=browser_kind) as ej:
        if not ej.ensure_login():
            raise RuntimeError("登录失败，请检查账号密码或单位。")

        page = ej.page
        on_progress("status", 30, f"正在拉取 {apply_date} 待审批日计划…")

        # 1. 通过加密接口拉取全部日计划（含已审批+待审批；带跳转重试，防止登录态自动重定向打断 evaluate）
        fetch_res = {"ok": False, "list": []}
        for attempt in range(3):
            try:
                page.wait_for_load_state("domcontentloaded", timeout=15000)
                page.wait_for_function("() => Array.isArray(window.webpackJsonp) && window.webpackJsonp.length > 0", timeout=20000)
                fetch_res = page.evaluate(
            """async (args) => {
                // 优先使用平台挂载在 Vue.$fn 上的官方加密通道与明文 userId
                let vFn = null;
                for (const el of document.querySelectorAll('*')) {
                    if (el.__vue__ && el.__vue__.$fn) { vFn = el.__vue__.$fn; break; }
                }
                const safeGet = (k) => {
                    try { if (vFn && vFn.getLocal) { const r = vFn.getLocal(k); if (r) return r; } } catch (e) {}
                    try { if (vFn && vFn.getStore) { const r = vFn.getStore(k); if (r) return r; } } catch (e) {}
                    return null;
                };
                const uInfo = safeGet('userInfo') || (vFn && vFn.getUserInfo ? vFn.getUserInfo() : null) || {};
                let userId = (uInfo && uInfo.userId) || safeGet('userId') || '';

                const opt = { isEncrypt: true, hideErrorMsg: true, hideBizMsg: true, resType: 'undefine' };
                const reqBody = {
                    huvFlag: 1,
                    page: { extra: {}, pageNo: 1, pageSize: 100 },
                    levelType: '02',
                    approveStatus: '00',
                    singleProjectCode: args.singlePrj,
                    biddingSectionCode: args.biddingSec,
                    applyTime: args.applyDate,
                    riskLevelList: [],
                    workProcedure: '',
                    workSiteName: '',
                    ticketNo: '',
                    teamId: '',
                    userId: userId,
                    isPc: 1,
                };

                if (vFn && typeof vFn.postObj === 'function') {
                    try {
                        const r = await vFn.postObj('/ebuild2-domain-security-work/v1/taskDaily/list', reqBody, opt);
                        if (r && r.success && r.data && Array.isArray(r.data.list)) {
                            window.__dpPostFn = (u, d, o) => vFn.postObj(u, d, o);
                            return { ok: true, total: r.data.list.length, userId, list: r.data.list };
                        }
                    } catch (e) {}
                }

                let wpReq = null;
                const id = '__dp_api_' + Date.now();
                window.webpackJsonp.push([[id], {[id]: (m, e, r) => { wpReq = r; }}, [[id]]]);
                let postFn = null;
                let allCards = [];
                for (const modId of Object.keys(wpReq.c)) {
                    const exp = wpReq.c[modId] && wpReq.c[modId].exports;
                    if (!exp || typeof exp !== 'object') continue;
                    for (const k of Object.keys(exp)) {
                        const fn = exp[k];
                        if (typeof fn !== 'function') continue;
                        const s = fn.toString();
                        if (s.includes('isEncrypt') && s.includes('hideErrorMsg') && s.includes('hideBizMsg')) {
                            try {
                                const r = await fn('/ebuild2-domain-security-work/v1/taskDaily/list', reqBody, opt);
                                if (r && r.success && r.data && Array.isArray(r.data.list)) {
                                    postFn = fn;
                                    window.__dpPostFn = fn;
                                    allCards = r.data.list;
                                    break;
                                }
                            } catch (e) {}
                        }
                    }
                    if (postFn) break;
                }
                return { ok: !!postFn, total: allCards.length, userId, list: allCards };
            }""",
            {"singlePrj": single_prj, "biddingSec": bidding_sec, "applyDate": apply_date},
                )
                if fetch_res.get("ok"):
                    break
                if attempt < 2:
                    log(f"日计划接口返回未就绪，第 {attempt + 1} 次自动重新登录后重试…")
                    ej.login()
                    page = ej.page
            except Exception as e:
                if attempt == 2:
                    raise
                log(f"页面跳转或会话失效（{type(e).__name__}），第 {attempt + 1} 次自动重登并重试拉取日计划…")
                try:
                    ej.login()
                    page = ej.page
                except Exception:
                    page.wait_for_timeout(2000)
        if not fetch_res.get("ok"):
            raise RuntimeError("未能调用日计划查询接口，请确认网络或账号权限。")

        cards = fetch_res["list"]
        log(f"拉取到 {apply_date} 待审批日计划卡片：{len(cards)} 张")

        # 1.5 预先扫描同基础拆单 / 作业票号不一致 / 重复提报 & 班组漏报分项
        anomalies = analyze_card_anomalies(cards, target_work_date=rule_cfg.target_work_date)
        pre_missing = check_missing_plans(
            cards,
            [],
            plan_data,
            target_work_date=rule_cfg.target_work_date,
            anomalies=anomalies,
            optional_transport=rule_cfg.optional_transport,
        )
        team_missing_map = pre_missing.get("leaderIssueMap") or {}

        # 2. 逐卡片逐行核对（严格仅纳入当前账号有审批权限的待审批行 isHaveApproveButton == 1，绝不重复审批已流转到监理的记录）
        all_results = []
        card_actions = []
        skipped_done_cnt = 0
        for card in cards:
            pass_items = []
            reject_items = []
            for tk in (card.get("dailyTicketList") or []):
                for rk in (tk.get("dailyRiskList") or []):
                    is_pending = str(rk.get("isHaveApproveButton")) == "1"
                    if not is_pending:
                        skipped_done_cnt += 1
                        continue
                    ev = evaluate_risk_item(
                        card,
                        rk,
                        plan_data,
                        rule_cfg,
                        anomalies=anomalies,
                        team_missing_map=team_missing_map,
                    )
                    if dry_run:
                        ev["execResult"] = "预演-拟通过" if ev["pass"] else ("预演-拟退回" if ev["action"] == "reject" else "预演-跳过不审")
                    all_results.append(ev)
                    if ev["action"] == "approve":
                        pass_items.append(ev)
                    elif ev["action"] == "reject":
                        reject_items.append(ev)
            if pass_items or reject_items:
                card_actions.append({
                    "teamName": str(card.get("teamName") or ""),
                    "batchNo": str(card.get("batchNo") or ""),
                    "pass_items": pass_items,
                    "reject_items": reject_items,
                })

        on_progress(
            "status",
            55,
            f"核对完成：本次待审 {len(all_results)} 条（符合 {sum(1 for x in all_results if x['pass'])} / 不符 {sum(1 for x in all_results if not x['pass'])}），已跳过已批/流转 {skipped_done_cnt} 条",
        )

        # 3. 如果是非预演模式且有需要执行的审批动作，直接调用加密后端接口批量通过/退回（无需跳页与点弹窗）
        approved_cnt = 0
        rejected_cnt = 0
        if not dry_run and card_actions:
            on_progress("status", 65, "正在通过加密接口执行全自动审批（自动关联监理项目部）…")
            for idx, ca in enumerate(card_actions, 1):
                if ca["pass_items"]:
                    ok, msg = _call_approve_api(page, bidding_sec, ca["pass_items"], "approve")
                    for it in ca["pass_items"]:
                        it["execResult"] = "已接口通过" if ok else f"通过失败:{msg}"
                    if ok:
                        approved_cnt += len(ca["pass_items"])
                    log(f"[{idx}/{len(card_actions)}] {ca['teamName']} 接口通过：{msg}")
                    on_progress("status", 65 + int(25 * idx / len(card_actions)), f"{ca['teamName']}：{msg}")

                if ca["reject_items"] and rule_cfg.fail_action == "reject":
                    leader_name = ca["reject_items"][0].get("leader", "")
                    reason = build_reject_reason(
                        ca["teamName"],
                        leader_name,
                        ca["reject_items"],
                        prefix=rule_cfg.reject_reason_prefix,
                    )
                    ok, msg = _call_approve_api(page, bidding_sec, ca["reject_items"], "reject", reject_reason=reason)
                    for it in ca["reject_items"]:
                        it["execResult"] = "已接口退回" if ok else f"退回失败:{msg}"
                    if ok:
                        rejected_cnt += len(ca["reject_items"])
                    log(f"[{idx}/{len(card_actions)}] {ca['teamName']} 接口退回：{msg} | 原因：{reason}")

            # 其余未执行动作的标记为跳过
            for ev in all_results:
                if not ev.get("execResult"):
                    ev["execResult"] = "已跳过不审"

    # 4. 核实哪些计划班组尚未提报、漏报分项、同基础拆单或票号不一致（对比全量卡片）
    missing_info = check_missing_plans(
        cards,
        all_results,
        plan_data,
        target_work_date=rule_cfg.target_work_date,
        anomalies=anomalies,
        optional_transport=rule_cfg.optional_transport,
    )
    missing_brief = build_missing_brief(missing_info, apply_date, rule_cfg.target_work_date)
    log(
        f"班组提报核查：计划 {missing_info['totalPlanTeams']} 个 | 已齐报 {missing_info.get('completeCount', 0)} 个 | "
        f"漏项/拆单/票号异常 {missing_info.get('incompleteCount', 0)} 个 | 未报 {missing_info['missingCount']} 个"
    )

    ts = time.strftime("%Y%m%d_%H%M%S")
    mode_tag = "预演核对" if dry_run else "全自动审批"
    html_path = export_approval_html(
        all_results,
        {"mode": mode_tag, "applyDate": apply_date, "targetDate": rule_cfg.target_work_date},
        out_dir / f"日计划{mode_tag}报告_{ts}.html",
        missing_info=missing_info,
        missing_brief=missing_brief,
    )
    xlsx_path = export_approval_excel(
        all_results,
        out_dir / f"日计划{mode_tag}台账_{ts}.xlsx",
        missing_info=missing_info,
    )

    return {
        "dry_run": dry_run,
        "apply_date": apply_date,
        "target_date": rule_cfg.target_work_date,
        "total": len(all_results),
        "passed": sum(1 for x in all_results if x["pass"]),
        "failed": sum(1 for x in all_results if not x["pass"]),
        "approved": approved_cnt,
        "rejected": rejected_cnt,
        "results": all_results,
        "missing_info": missing_info,
        "missing_brief": missing_brief,
        "html_path": str(html_path),
        "xlsx_path": str(xlsx_path),
    }


def fetch_ejijian_daily_tickets(
    job_date: str = "",
    account: str = "",
    password: str = "",
    unit: str = "外部单位",
    browser_kind: str = "auto",
    on_progress=None,
) -> dict:
    """
    通过常驻静默浏览器只读拉取 e基建 2.0 的日计划作业票数据，用于与日报系统三方交叉核验。
    自动同时查询 (job_date - 1天) 提报的次日计划与 job_date 当天补报计划，避免漏查。
    返回 {"tickets": set, "by_ticket": dict, "by_leader": dict, "card_count": int}
    """
    import re as _re
    on_progress = on_progress or (lambda *a, **k: None)
    cfg_path = sgcc_env.data_dir() / "config.json"
    cfg = {}
    if cfg_path.exists():
        try:
            cfg = json.loads(cfg_path.read_text(encoding="utf-8-sig"))
        except Exception:
            cfg = {}
    account = account or cfg.get("account", "")
    password = password or cfg.get("password", "")
    unit = unit or cfg.get("unit", "外部单位")
    if not account or not password:
        raise RuntimeError("请先在右上角「账号设置」配置 e基建 2.0 账号和密码，才能开启三方联动核验。")

    target_dt = str(job_date or "").strip() or time.strftime("%Y-%m-%d")
    try:
        dt_obj = datetime.datetime.strptime(target_dt, "%Y-%m-%d")
        prev_dt = (dt_obj - datetime.timedelta(days=1)).strftime("%Y-%m-%d")
        apply_dates = [prev_dt, target_dt]
    except Exception:
        apply_dates = [time.strftime("%Y-%m-%d")]

    single_prj, bidding_sec = _default_project_codes()
    all_cards = []

    on_progress("status", 18, f"正在联动 e基建 2.0 拉取 {target_dt} 权威作业票号…")
    with EjiJian(account=account, password=password, unit=unit, headless=False, browser_kind=browser_kind) as ej:
        if not ej.ensure_login():
            raise RuntimeError("e基建 2.0 登录失败，无法拉取日计划作业票号。")
        page = ej.page
        for a_date in apply_dates:
            for attempt in range(3):
                try:
                    page.wait_for_load_state("domcontentloaded", timeout=15000)
                    res = page.evaluate(
                        """async (args) => {
                            let vFn = null;
                            for (const el of document.querySelectorAll('*')) {
                                if (el.__vue__ && el.__vue__.$fn) { vFn = el.__vue__.$fn; break; }
                            }
                            if (!vFn || typeof vFn.postObj !== 'function') return { ok: false, list: [] };
                            const uInfo = (vFn.getLocal && vFn.getLocal('userInfo')) || {};
                            const userId = (uInfo && uInfo.userId) || '';
                            const opt = { isEncrypt: true, hideErrorMsg: true, hideBizMsg: true, resType: 'undefine' };
                            const r = await vFn.postObj('/ebuild2-domain-security-work/v1/taskDaily/list', {
                                huvFlag: 1,
                                page: { extra: {}, pageNo: 1, pageSize: 200 },
                                levelType: '02',
                                approveStatus: '00',
                                singleProjectCode: args.singlePrj,
                                biddingSectionCode: args.biddingSec,
                                applyTime: args.applyDate,
                                riskLevelList: [],
                                workProcedure: '',
                                workSiteName: '',
                                ticketNo: '',
                                teamId: '',
                                userId: userId,
                                isPc: 1,
                            }, opt);
                            if (r && r.success && r.data && Array.isArray(r.data.list)) {
                                return { ok: true, list: r.data.list };
                            }
                            return { ok: false, list: [] };
                        }""",
                        {"singlePrj": single_prj, "biddingSec": bidding_sec, "applyDate": a_date},
                    )
                    if res.get("ok"):
                        all_cards.extend(res.get("list") or [])
                        break
                    if attempt < 2:
                        ej.login()
                        page = ej.page
                except Exception:
                    if attempt == 2:
                        raise
                    ej.login()
                    page = ej.page

    def _norm_tk(s: str) -> str:
        t = _re.sub(r"[\s\u3000\u00a0]+", "", str(s or "")).upper()
        return _re.sub(r"[－—–_]", "-", t)

    tickets_set = set()
    by_ticket = {}
    by_leader = {}

    for card in all_cards:
        tname = str(card.get("teamName") or "")
        # 从 "线路基础-张某某1班" 提取班组长 "张某某"
        m = _re.search(r"[-—_]([\u4e00-\u9fa5]{2,5})\d*班", tname)
        leader = m.group(1) if m else ""
        for tk in (card.get("dailyTicketList") or []):
            tno_raw = str(tk.get("ticketNo") or "").strip()
            tno = _norm_tk(tno_raw)
            if not tno:
                continue
            rks = tk.get("dailyRiskList") or []
            # 过滤计划作业日期（若记录有 planWorkTime 且与 target_dt 不一致则跳过）
            matched_date = False
            towers = []
            risk_levels = []
            for rk in rks:
                pwt = str(rk.get("planWorkTime") or rk.get("plannedStartTime") or "")[:10]
                if not pwt or pwt == target_dt:
                    matched_date = True
                    ws = str(rk.get("workSiteName") or "").strip()
                    if ws and ws not in towers:
                        towers.append(ws)
                    rl = rk.get("riskLevel")
                    if rl is not None:
                        risk_levels.append(str(rl))
            if not matched_date and rks:
                continue

            tickets_set.add(tno)
            info = by_ticket.setdefault(tno, {
                "ticketNo": tno,
                "leader": leader,
                "teamName": tname,
                "towers": [],
                "riskLevels": [],
            })
            for tw in towers:
                if tw not in info["towers"]:
                    info["towers"].append(tw)
            for rl in risk_levels:
                if rl not in info["riskLevels"]:
                    info["riskLevels"].append(rl)
            if leader:
                lst = by_leader.setdefault(leader, [])
                if tno not in lst:
                    lst.append(tno)

    log(f"e基建 2.0 联动拉取完成（作业日 {target_dt}）：共 {len(tickets_set)} 个权威作业票号（来自 {len(all_cards)} 张日计划卡）")
    return {
        "job_date": target_dt,
        "tickets": tickets_set,
        "by_ticket": by_ticket,
        "by_leader": by_leader,
        "card_count": len(all_cards),
    }
