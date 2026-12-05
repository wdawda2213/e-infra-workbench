# -*- coding: utf-8 -*-
"""
站班会照片一键批量抓取 + YOLOv8n 多人合照智能挑选核心
====================================================
流程：
  1. 复用浏览器直连登录 e基建2.0；
  2. 调用 queryToolBoxTalkListPagePc 一次性拉取指定日期的全部站班会记录；
  3. 自动过滤 fileType='03' 的单人打卡照，并发下载全部 fileType='01' 现场照；
  4. 本地离线调用 YOLOv8n ONNX 逐张数人头打分，自动挑出每场站班会的「多人合照」；
  5. 自动关联班组人员名单补齐技术员/安全员/班组类型，生成 HTML 挑图复核画廊。
"""
import base64
import datetime
import html
import json
import re
import time
from pathlib import Path

import sgcc_env
from sgcc_core import EjiJian, log
from photo_classifier import GroupPhotoDetector, normalize_image_bytes

# 默认工程与标段编码（会自动从页面或 last_raw.json 动态读取覆盖）
DEFAULT_SINGLE_PRJ = "YOUR_PROJECT_CODE"
DEFAULT_BIDDING_SEC = "YOUR_BIDDING_SECTION"

SUODAO_LEADERS = {
    "沙马史布", "覃光辉", "李宗平", "倪建华",
    "苟元成", "鲁月", "陶会强", "柳金飞",
}


def match_unit(tower: str) -> str:
    m = re.match(r"^(\d)([LR])(\d{3})$", tower.strip())
    if not m:
        return "未知"
    line, side, num = int(m.group(1)), m.group(2), int(m.group(3))
    val = line * 1000 + num
    if side == "L":
        if 1070 <= val <= 2027:
            return "钜强"
        if 2028 <= val <= 2075:
            return "升辉"
    else:
        if 1067 <= val <= 2027:
            return "武翔"
        if 2028 <= val <= 2071:
            return "安凯"
    return "未知"


def load_team_role_lookup() -> dict:
    """从本机 last_raw.json 构建 负责人 -> {jsy, aqy, teamType} 查找表，自动补全技术员。"""
    lookup = {}
    p = sgcc_env.data_dir() / "last_raw.json"
    if not p.exists():
        return lookup
    try:
        teams = json.loads(p.read_text(encoding="utf-8-sig"))
    except Exception:
        return lookup
    for t in teams or []:
        leader = str(t.get("leader") or "").strip()
        if not leader:
            continue
        tname = str(t.get("workingTeamName") or "")
        ttype = str(t.get("workingTeamType") or "")
        jsy = ""
        aqy = ""
        techs = t.get("technology") or []
        if techs and isinstance(techs, list) and isinstance(techs[0], dict):
            jsy = str(techs[0].get("name") or "").strip()
        safes = t.get("safe") or []
        if safes and isinstance(safes, list) and isinstance(safes[0], dict):
            aqy = str(safes[0].get("name") or "").strip()
        for m in (t.get("members") or []):
            post = str(m.get("post") or "")
            if not jsy and "技术员" in post:
                jsy = str(m.get("name") or "").strip()
            if not aqy and "安全员" in post:
                aqy = str(m.get("name") or "").strip()
        is_suodao = ("索道" in tname) or ("索道" in ttype) or (leader in SUODAO_LEADERS)
        lookup[leader] = {
            "jsy": jsy,
            "aqy": aqy,
            "banzu": "索道班" if is_suodao else "基础班",
            "singleProjectCode": t.get("singleProjectCode") or "",
            "biddingSectionCode": t.get("biddingSectionCode") or "",
        }
    return lookup


def _next_day_str(date_str: str) -> str:
    dt = datetime.datetime.strptime(date_str, "%Y-%m-%d")
    return (dt + datetime.timedelta(days=1)).strftime("%Y-%m-%d")


def _safe_filename(s: str) -> str:
    return re.sub(r'[\\/:*?"<>|\r\n]+', "_", str(s or "")).strip("_")[:60]


def fetch_and_pick_zbh_photos(
    date_str: str,
    out_dir,
    account: str = "",
    password: str = "",
    unit: str = "外部单位",
    min_persons: int = 5,
    save_all_candidates: bool = False,
    concurrency: int = 8,
    browser_kind: str = "auto",
    on_progress=None,
) -> dict:
    """拉取指定日期的全部站班会并智能挑出每场的最佳多人合照。"""
    on_progress = on_progress or (lambda *a, **k: None)
    out_dir = Path(out_dir)
    picked_dir = out_dir / f"站班会多人合照_{date_str}"
    picked_dir.mkdir(parents=True, exist_ok=True)
    all_dir = out_dir / f"全部原始照片_{date_str}"
    if save_all_candidates:
        all_dir.mkdir(parents=True, exist_ok=True)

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

    role_lookup = load_team_role_lookup()
    single_prj = DEFAULT_SINGLE_PRJ
    bidding_sec = DEFAULT_BIDDING_SEC
    for info in role_lookup.values():
        if info.get("singleProjectCode") and info.get("biddingSectionCode"):
            single_prj = info["singleProjectCode"]
            bidding_sec = info["biddingSectionCode"]
            break

    detector = GroupPhotoDetector(min_group_people=min_persons)
    next_day = _next_day_str(date_str)

    on_progress("status", 5, "正在启动浏览器并登录 e基建2.0…")
    with EjiJian(account=account, password=password, unit=unit, headless=False, browser_kind=browser_kind) as ej:
        if not ej.ensure_login():
            raise RuntimeError("登录失败，请检查账号密码或单位。")

        page = ej.page
        on_progress("status", 15, f"正在拉取 {date_str} 站班会清单…")

        # 1. 初始化加密 POST & Blob 下载通道，并查询当日站班会列表（带会话失效自动重登重试）
        init = {"ok": False, "count": 0, "list": []}
        for attempt in range(3):
            try:
                page.wait_for_load_state("domcontentloaded", timeout=15000)
                page.wait_for_function("() => Array.isArray(window.webpackJsonp) && window.webpackJsonp.length > 0", timeout=20000)
                init = page.evaluate(
            """async (params) => {
                let wpReq = null;
                const id = '__zbh_api_' + Date.now();
                window.webpackJsonp.push([[id], {[id]: (m, e, r) => { wpReq = r; }}, [[id]]]);
                const opt = { isEncrypt: true, hideErrorMsg: true, hideBizMsg: true, resType: 'undefine' };
                let postFn = null;
                let blobFn = null;
                let list = [];
                for (const modId of Object.keys(wpReq.c)) {
                    const exp = wpReq.c[modId] && wpReq.c[modId].exports;
                    if (!exp || typeof exp !== 'object') continue;
                    for (const k of Object.keys(exp)) {
                        const fn = exp[k];
                        if (typeof fn !== 'function') continue;
                        const s = fn.toString();
                        if (!postFn && s.includes('isEncrypt') && s.includes('hideErrorMsg') && s.includes('hideBizMsg')) {
                            try {
                                const r = await fn('/ebuild2-domain-security-work/v1/toolBoxTalk/queryToolBoxTalkListPagePc', {
                                    huvFlag: '1',
                                    clientFlag: 1,
                                    page: { pageNo: 1, pageSize: 200 },
                                    roleCodes: ['2'],
                                    singleProjectCode: params.singlePrj,
                                    biddingSectionCode: params.biddingSec,
                                    currentConstrDateStart: params.dateStr,
                                    currentConstrDateEnd: params.nextDay,
                                    dateRange: [params.dateStr, params.nextDay],
                                }, opt);
                                if (r && r.success && r.data && Array.isArray(r.data.list)) {
                                    postFn = fn;
                                    list = r.data.list;
                                }
                            } catch (e) {}
                        }
                        if (!blobFn && s.includes('client-type') && s.includes('cis-token') && s.includes('cis-random-key') && s.includes('blob')) {
                            blobFn = fn;
                        }
                    }
                }
                window.__ZBH_BLOB_FN = blobFn;
                return { ok: !!(postFn && blobFn), count: list.length, list };
            }""",
            {"singlePrj": single_prj, "biddingSec": bidding_sec, "dateStr": date_str, "nextDay": next_day},
                )
                if init.get("ok"):
                    break
                if attempt < 2:
                    log(f"站班会接口未就绪，第 {attempt + 1} 次自动重登并重试…")
                    ej.login()
                    page = ej.page
            except Exception as e:
                if attempt == 2:
                    raise
                log(f"站班会接口调用遇到页面异常（{type(e).__name__}），第 {attempt + 1} 次自动重登重试…")
                try:
                    ej.login()
                    page = ej.page
                except Exception:
                    page.wait_for_timeout(1500)
        if not init.get("ok"):
            raise RuntimeError("未能初始化站班会接口或照片下载通道。")

        meetings = init["list"]
        # 严格按当前日期过滤（因为接口 dateRange 结束日传了次日）
        meetings = [m for m in meetings if str(m.get("currentConstrDate") or "").startswith(date_str)] or meetings
        total_m = len(meetings)
        log(f"拉取到 {date_str} 站班会共 {total_m} 场")
        on_progress("status", 20, f"共 {total_m} 场站班会，开始并发下载并智能识别多人合照…")

        records = []
        stats = {"total_meetings": total_m, "total_photos_checked": 0, "group_picked": 0, "fallback_picked": 0, "no_photo": 0}

        for idx, m in enumerate(meetings, 1):
            tower_raw = str(m.get("workSiteName") or "").strip()
            leader = str(m.get("leaderName") or "").strip()
            safe_name = str(m.get("safeStringNames") or "").strip()
            files = m.get("dailyMeetingFileList") or []

            # 优先只看 fileType == '01'（现场站班会照片），若没有再兜底看全部
            cand_files = [f for f in files if str(f.get("fileType") or "") == "01"]
            if not cand_files:
                cand_files = list(files)

            fids = [
                {
                    "w": f.get("watermarkFileId") or "",
                    "o": f.get("fileId") or "",
                    "id": f.get("id") or "",
                }
                for f in cand_files
                if (f.get("watermarkFileId") or f.get("fileId") or f.get("id"))
            ]

            # 并发下载该场站班会的全部候选照片（首次自动锁定有效参数字段名，后续直接复用）
            dl_results = []
            if fids:
                dl_results = page.evaluate(
                    """async (args) => {
                        const blobFn = window.__ZBH_BLOB_FN;
                        const dlOne = async (item) => {
                            const tryPayloads = [];
                            if (window.__ZBH_DL_MODE) {
                                const [k, src] = window.__ZBH_DL_MODE;
                                if (item[src]) tryPayloads.push([[k, src], { [k]: item[src] }]);
                            }
                            for (const [k, src] of [
                                ['attachmentId', 'w'], ['attId', 'w'],
                                ['attachmentId', 'o'], ['attId', 'o'],
                                ['id', 'id'], ['businessId', 'id']
                            ]) {
                                if (item[src]) tryPayloads.push([[k, src], { [k]: item[src] }]);
                            }
                            for (const [mode, payload] of tryPayloads) {
                                try {
                                    const resp = await blobFn('/apit/ebuild2-common-integrate-uds/v1/fileDownload/download', payload);
                                    const blob = resp && resp.data;
                                    if (!blob || blob.size < 500) continue;
                                    window.__ZBH_DL_MODE = mode;
                                    const b64 = await new Promise((resolve, reject) => {
                                        const fr = new FileReader();
                                        fr.onloadend = () => resolve(String(fr.result || '').split(',')[1] || '');
                                        fr.onerror = reject;
                                        fr.readAsDataURL(blob);
                                    });
                                    return { fid: item.w || item.o || item.id, ok: true, b64 };
                                } catch (e) {}
                            }
                            return { fid: item.w || item.o || item.id, ok: false };
                        };
                        const out = [];
                        for (let i = 0; i < args.fids.length; i += args.conc) {
                            const batch = args.fids.slice(i, i + args.conc);
                            const res = await Promise.all(batch.map(dlOne));
                            out.push(...res);
                        }
                        return out;
                    }""",
                    {"fids": fids, "conc": concurrency},
                )

            # 对下载的候选照片用 YOLOv8n 逐张数人头打分
            scored = []
            for k, item in enumerate(dl_results):
                if not item.get("ok") or not item.get("b64"):
                    continue
                img_bytes = normalize_image_bytes(base64.b64decode(item["b64"]))
                stats["total_photos_checked"] += 1
                analysis = detector.analyze_bytes(img_bytes)
                scored.append({
                    "fid": item["fid"],
                    "bytes": img_bytes,
                    "analysis": analysis,
                    "meta": cand_files[k] if k < len(cand_files) else {},
                })
                if save_all_candidates:
                    sub = all_dir / f"{idx:02d}_{_safe_filename(tower_raw)}_{_safe_filename(leader)}"
                    sub.mkdir(parents=True, exist_ok=True)
                    (sub / f"{k+1:02d}_人数{analysis['person_count']}_分{int(analysis['score'])}.jpg").write_bytes(img_bytes)

            scored.sort(key=lambda x: (x["analysis"]["score"], x["analysis"]["person_count"]), reverse=True)
            best = scored[0] if scored else None

            # 解析塔号、归属单位、技术员、图注
            raw_towers = re.findall(r"[12][LR]\d{3}(?:~[12][LR]\d{3})?", tower_raw)
            tower_exprs = list(dict.fromkeys(raw_towers))
            tower_str = "、".join(tower_exprs) if tower_exprs else tower_raw
            single_towers = re.findall(r"[12][LR]\d{3}", tower_raw)
            units = list(dict.fromkeys(match_unit(t) for t in single_towers)) if single_towers else ["未知"]
            unit_str = "/".join(units)

            rinfo = role_lookup.get(leader, {})
            aqy = safe_name or rinfo.get("aqy", "")
            jsy = rinfo.get("jsy", "")
            banzu = rinfo.get("banzu") or ("索道班" if leader in SUODAO_LEADERS else "基础班")

            cap_roles = f"施工班组长{leader}"
            if aqy:
                cap_roles += f"、安全员{aqy}"
            if jsy:
                cap_roles += f"、技术员{jsy}"
            caption = f"攀西特工程2标{unit_str}-{leader}-{banzu}{tower_str}施工现场站班会，{cap_roles}"

            picked_path = ""
            picked_bytes = None
            picked_info = {"person_count": 0, "is_group": False, "score": 0.0, "label": "无照片"}

            if best:
                picked_info = best["analysis"]
                if picked_info["person_count"] >= min_persons:
                    stats["group_picked"] += 1
                    picked_bytes = best["bytes"]
                else:
                    stats["fallback_picked"] += 1
                    picked_bytes = best["bytes"]
                fname = f"{idx:02d}_{_safe_filename(tower_str)}_{_safe_filename(leader)}_检出{picked_info['person_count']}人.jpg"
                p_out = picked_dir / fname
                p_out.write_bytes(picked_bytes)
                picked_path = str(p_out)
            else:
                stats["no_photo"] += 1

            records.append({
                "seq": idx,
                "id": m.get("id", ""),
                "date": date_str,
                "tower": tower_str,
                "unit": unit_str,
                "fzr": leader,
                "aqy": aqy,
                "jsy": jsy,
                "banzu": banzu,
                "risk": str(m.get("reAssessmentRiskLevelChines") or ""),
                "headcount": m.get("currentConstrHeadcount") or 0,
                "startTime": str(m.get("workStartTime") or ""),
                "caption": caption,
                "total_candidates": len(scored),
                "picked_path": picked_path,
                "picked_bytes": picked_bytes,
                "picked_info": picked_info,
            })
            pct = 20 + int(75 * idx / max(total_m, 1))
            on_progress("item", pct, f"[{idx}/{total_m}] {tower_str} {leader}：从 {len(scored)} 张中选出「{picked_info['label']}」")
            log(f"[{idx}/{total_m}] {tower_str} {leader}：候选 {len(scored)} 张 -> {picked_info['label']} (分={picked_info['score']})")

    # 生成 HTML 挑图复核画廊
    gallery_path = _export_gallery_html(records, stats, date_str, out_dir / f"站班会挑图复核_{date_str}.html")
    return {
        "date": date_str,
        "stats": stats,
        "records": records,
        "picked_dir": str(picked_dir),
        "gallery_path": str(gallery_path),
    }


def _export_gallery_html(records: list, stats: dict, date_str: str, out_path: Path) -> Path:
    cards = []
    for r in records:
        info = r["picked_info"]
        badge_cls = "ok" if info["is_group"] else "warn"
        img_tag = ""
        if r["picked_path"]:
            rel = Path(r["picked_path"]).relative_to(out_path.parent).as_posix()
            img_tag = f'<img src="{html.escape(rel)}" loading="lazy" alt="">'
        else:
            img_tag = '<div class="noimg">无可用照片</div>'
        cards.append(f"""
        <div class="card">
          <div class="imgbox">{img_tag}<span class="badge {badge_cls}">{html.escape(info['label'])}</span></div>
          <div class="meta">
            <div class="title">{r['seq']}. {html.escape(r['tower'])} · {html.escape(r['fzr'])}（{html.escape(r['banzu'])}）</div>
            <div class="sub">候选 {r['total_candidates']} 张 | 实到 {r['headcount']} 人 | 风险 {html.escape(r['risk'])}级 | {html.escape(r['startTime'])}</div>
            <div class="cap">{html.escape(r['caption'])}</div>
          </div>
        </div>""")

    page = f"""<!DOCTYPE html>
<html lang="zh-CN"><head><meta charset="UTF-8"><title>站班会多人合照挑图复核 - {date_str}</title>
<style>
  body {{ margin: 0; font-family: "Microsoft YaHei", sans-serif; background: #f3f5f8; color: #1f2937; }}
  .wrap {{ max-width: 1380px; margin: 0 auto; padding: 20px; }}
  .head {{ background: linear-gradient(135deg,#0f4c5c,#1f6f8b); color:#fff; padding:18px 24px; border-radius:14px; margin-bottom:18px; }}
  .head h1 {{ margin:0 0 6px; font-size:20px; }}
  .grid {{ display:grid; grid-template-columns:repeat(auto-fill, minmax(340px, 1fr)); gap:16px; }}
  .card {{ background:#fff; border-radius:12px; overflow:hidden; border:1px solid #e5e7eb; box-shadow:0 2px 8px rgba(0,0,0,.04); }}
  .imgbox {{ position:relative; height:230px; background:#111; display:flex; align-items:center; justify-content:center; }}
  .imgbox img {{ width:100%; height:100%; object-fit:cover; }}
  .noimg {{ color:#9ca3af; }}
  .badge {{ position:absolute; left:10px; top:10px; padding:4px 10px; border-radius:999px; font-size:12px; font-weight:600; color:#fff; }}
  .badge.ok {{ background:rgba(5,150,105,.92); }}
  .badge.warn {{ background:rgba(217,119,6,.92); }}
  .meta {{ padding:12px 14px; }}
  .title {{ font-weight:700; font-size:14px; margin-bottom:4px; }}
  .sub {{ font-size:12px; color:#6b7280; margin-bottom:6px; }}
  .cap {{ font-size:12px; color:#374151; line-height:1.45; background:#f8fafc; padding:6px 8px; border-radius:6px; }}
</style></head><body><div class="wrap">
  <div class="head">
    <h1>e基建 2.0 · 站班会多人合照自动挑图复核（{date_str}）</h1>
    <div>共 {stats['total_meetings']} 场站班会 | 累计检测 {stats['total_photos_checked']} 张现场照片 | 成功命中多人合照 {stats['group_picked']} 场 | 兜底 {stats['fallback_picked']} 场</div>
  </div>
  <div class="grid">{''.join(cards)}</div>
</div></body></html>"""
    out_path.write_text(page, encoding="utf-8")
    return out_path
