import copy
import datetime
import io
import os
import re
import zipfile
import xml.etree.ElementTree as ET

import docx
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm

from .plan_parser import build_plan_line
from .station_parser import build_station_caption


DEFAULT_IMG_PPR_XML = (
    f'<w:pPr {nsdecls("w")}>'
    '<w:keepNext w:val="1"/>'
    '<w:spacing w:line="360" w:lineRule="auto"/>'
    '<w:jc w:val="center"/>'
    '<w:rPr>'
    '<w:rFonts w:hint="eastAsia" w:ascii="宋体" w:hAnsi="宋体" w:eastAsia="宋体" w:cs="宋体"/>'
    '<w:sz w:val="28"/><w:szCs w:val="28"/>'
    '</w:rPr>'
    '</w:pPr>'
)

DEFAULT_CAP_PPR_XML = (
    f'<w:pPr {nsdecls("w")}>'
    '<w:spacing w:line="360" w:lineRule="auto"/>'
    '<w:ind w:firstLine="560" w:firstLineChars="200"/>'
    '<w:jc w:val="both"/>'
    '<w:rPr>'
    '<w:rFonts w:hint="eastAsia" w:ascii="宋体" w:hAnsi="宋体" w:eastAsia="宋体" w:cs="宋体"/>'
    '<w:sz w:val="28"/><w:szCs w:val="28"/>'
    '</w:rPr>'
    '</w:pPr>'
)

DEFAULT_SONG_14PT_RPR_XML = (
    f'<w:rPr {nsdecls("w")}>'
    '<w:rFonts w:hint="eastAsia" w:ascii="宋体" w:hAnsi="宋体" w:eastAsia="宋体" w:cs="宋体"/>'
    '<w:color w:val="auto"/>'
    '<w:sz w:val="28"/><w:szCs w:val="28"/>'
    '<w:lang w:val="en-US" w:eastAsia="zh-CN"/>'
    '</w:rPr>'
)


def remove_paragraph(paragraph):
    p = paragraph._element
    parent = p.getparent()
    if parent is not None:
        parent.remove(p)


def apply_pPr(paragraph, pPr_template):
    if pPr_template is None:
        return
    old = paragraph._p.find(qn("w:pPr"))
    if old is not None:
        paragraph._p.remove(old)
    paragraph._p.insert(0, copy.deepcopy(pPr_template))


def apply_rPr(run, rPr_template):
    if rPr_template is None:
        return
    old = run._r.find(qn("w:rPr"))
    if old is not None:
        run._r.remove(old)
    run._r.insert(0, copy.deepcopy(rPr_template))


def replace_paragraph_text_preserve_style(paragraph, new_text: str):
    """Replace full paragraph text while keeping the first text run's rPr intact."""
    rPr_template = None
    for r in paragraph.runs:
        if r.text:
            rPr = r._r.find(qn("w:rPr"))
            if rPr is not None:
                rPr_template = copy.deepcopy(rPr)
            break
    if rPr_template is None and paragraph.runs:
        rPr = paragraph.runs[0]._r.find(qn("w:rPr"))
        if rPr is not None:
            rPr_template = copy.deepcopy(rPr)

    # 清除所有现有 w:r
    for r_el in list(paragraph._p.findall(qn("w:r"))):
        paragraph._p.remove(r_el)

    new_run = paragraph.add_run(new_text)
    if rPr_template is not None:
        apply_rPr(new_run, rPr_template)


def format_cn_date(date_str: str) -> str:
    """Convert '2026-11-27' or '2026.11.27' -> '2026年11月27日'."""
    m = re.search(r"(\d{4})\D+(\d{1,2})\D+(\d{1,2})", str(date_str or ""))
    if not m:
        raise ValueError(f"日期格式无效：{date_str}（请使用 YYYY-MM-DD，例如 2026-11-27）")
    y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
    datetime.date(y, mo, d)  # validate calendar date
    return f"{y}年{mo:02d}月{d:02d}日"


def update_dates_and_weather(doc, date_str: str, weather_str: str = "") -> list[str]:
    cn_date = format_cn_date(date_str)
    weather_clean = (weather_str or "").strip()
    logs = []
    date_pattern = re.compile(r"\d{4}年\d{1,2}月\d{1,2}日")

    # 1. 更新顶部表格中的日期和天气
    seen_tc = set()
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                tc_id = id(cell._tc)
                if tc_id in seen_tc:
                    continue
                seen_tc.add(tc_id)
                for p in cell.paragraphs:
                    txt = p.text
                    if "日期：" in txt or date_pattern.search(txt):
                        new_txt = date_pattern.sub(cn_date, txt)
                        if weather_clean and "天气" in new_txt:
                            new_txt = re.sub(
                                r"(天气[：:]\s*)(\S*)",
                                rf"\g<1>{weather_clean}",
                                new_txt,
                            )
                        if new_txt != txt:
                            replace_paragraph_text_preserve_style(p, new_txt)
                            logs.append(f"已更新表格日期行：{new_txt.strip()}")

    # 2. 更新正文独立日期行 & 第四部分天气日期行
    for p in doc.paragraphs:
        txt = p.text
        stripped = txt.strip()
        if not stripped:
            continue
        if re.fullmatch(r"\d{4}年\d{1,2}月\d{1,2}日", stripped):
            new_txt = date_pattern.sub(cn_date, txt)
            if new_txt != txt:
                replace_paragraph_text_preserve_style(p, new_txt)
                logs.append(f"已更新正文标题日期：{new_txt.strip()}")
        elif "天气情况" in stripped and date_pattern.search(stripped):
            new_txt = date_pattern.sub(cn_date, txt)
            if new_txt != txt:
                replace_paragraph_text_preserve_style(p, new_txt)
                logs.append(f"已更新天气标题日期：{new_txt.strip()}")

    return logs


def update_section3_plan(doc, plan_records: list[dict]) -> list[str]:
    logs = []
    sec3_idx = None
    sec4_idx = None
    for i, p in enumerate(doc.paragraphs):
        t = p.text.strip()
        if sec3_idx is None and ("三、明日工作计划" in t or "明日工作计划" in t):
            sec3_idx = i
        elif sec3_idx is not None and ("四、当日天气情况" in t or "当日天气情况" in t):
            sec4_idx = i
            break

    if sec3_idx is None:
        raise RuntimeError("未在日报 Word 中找到“三、明日工作计划”标题。")
    if sec4_idx is None:
        raise RuntimeError("未在日报 Word 中找到“四、当日天气情况”标题，无法确定计划结束边界。")

    # 备份模板样式（找第一条非空计划段落）
    pPr_tpl = None
    rPr_tpl = None
    for p in doc.paragraphs[sec3_idx + 1 : sec4_idx]:
        if p.text.strip():
            pPr = p._p.find(qn("w:pPr"))
            if pPr is not None:
                pPr_tpl = copy.deepcopy(pPr)
            if p.runs:
                rPr = p.runs[0]._r.find(qn("w:rPr"))
                if rPr is not None:
                    rPr_tpl = copy.deepcopy(rPr)
            break

    if pPr_tpl is None:
        pPr_tpl = parse_xml(DEFAULT_CAP_PPR_XML)
    if rPr_tpl is None:
        rPr_tpl = parse_xml(DEFAULT_SONG_14PT_RPR_XML)

    sec4_para = doc.paragraphs[sec4_idx]

    # 删除旧的明日工作计划段落
    old_paras = list(doc.paragraphs[sec3_idx + 1 : sec4_idx])
    for p in old_paras:
        remove_paragraph(p)

    # 插入新的明日工作计划段落
    for idx, rec in enumerate(plan_records, start=1):
        rec["seq"] = idx
        line_text = build_plan_line(rec)
        rec["text"] = line_text
        new_p = sec4_para.insert_paragraph_before()
        apply_pPr(new_p, pPr_tpl)
        run = new_p.add_run(line_text)
        apply_rPr(run, rPr_tpl)

    logs.append(f"已更新“三、明日工作计划”：共写入 {len(plan_records)} 条计划。")
    return logs


def update_section4_weather(doc, weather_images: dict[str, bytes], cfg: dict) -> list[str]:
    logs = []
    sec4_idx = None
    sec5_idx = len(doc.paragraphs)
    for i, p in enumerate(doc.paragraphs):
        t = p.text.strip()
        if sec4_idx is None and ("四、当日天气情况" in t or "当日天气情况" in t):
            sec4_idx = i
        elif sec4_idx is not None and ("五、施工现场照片" in t or "施工现场照片" in t):
            sec5_idx = i
            break

    if sec4_idx is None:
        raise RuntimeError("未在日报 Word 中找到“四、当日天气情况”标题。")

    w_cm = float(cfg.get("weather_width_cm", 15.60))
    h_cm = float(cfg.get("weather_height_cm", 9.57))

    for city_name in ("盐源县", "西昌市"):
        img_bytes = weather_images.get(city_name)
        if not img_bytes:
            continue

        # 每次重新扫描，避免插入新段落导致索引偏移
        sec4_cur = None
        sec5_cur = len(doc.paragraphs)
        for i, p in enumerate(doc.paragraphs):
            t = p.text.strip()
            if sec4_cur is None and ("四、当日天气情况" in t or "当日天气情况" in t):
                sec4_cur = i
            elif sec4_cur is not None and ("五、施工现场照片" in t or "施工现场照片" in t):
                sec5_cur = i
                break

        title_idx = None
        for i in range(sec4_cur + 1, sec5_cur):
            if city_name in doc.paragraphs[i].text:
                title_idx = i
                break

        if title_idx is None:
            logs.append(f"警告：未在第四部分找到“{city_name}”标题行，已跳过。")
            continue

        # 在标题后查找紧邻的旧图片段落（到下一个含文本标题或 sec5_cur 为止）
        target_img_p = None
        next_non_empty_idx = sec5_cur
        for j in range(title_idx + 1, sec5_cur):
            pj = doc.paragraphs[j]
            has_img = "drawing" in pj._p.xml and "blip" in pj._p.xml
            if has_img:
                target_img_p = pj
                break
            if pj.text.strip():
                next_non_empty_idx = j
                break

        if target_img_p is not None:
            # 保留原段落属性，替换内部图片
            for r_el in list(target_img_p._p.findall(qn("w:r"))):
                target_img_p._p.remove(r_el)
            run = target_img_p.add_run()
            run.add_picture(io.BytesIO(img_bytes), width=Cm(w_cm), height=Cm(h_cm))
        else:
            anchor_p = doc.paragraphs[next_non_empty_idx] if next_non_empty_idx < len(doc.paragraphs) else None
            new_p = anchor_p.insert_paragraph_before() if anchor_p is not None else doc.add_paragraph()
            apply_pPr(new_p, parse_xml(DEFAULT_IMG_PPR_XML))
            run = new_p.add_run()
            run.add_picture(io.BytesIO(img_bytes), width=Cm(w_cm), height=Cm(h_cm))

        logs.append(f"已更新“四、当日天气情况” → {city_name}天气截图（{w_cm}cm×{h_cm}cm）。")

    return logs


def update_section5_photos(doc, station_records: list[dict], cfg: dict) -> list[str]:
    logs = []
    sec5_idx = None
    for i, p in enumerate(doc.paragraphs):
        if "五、施工现场照片" in p.text or "施工现场照片" in p.text:
            sec5_idx = i
            break

    if sec5_idx is None:
        raise RuntimeError("未在日报 Word 中找到“五、施工现场照片”标题。")

    # 尝试从已有示例段落中复制样式
    img_pPr_tpl = None
    cap_pPr_tpl = None
    cap_rPr_tpl = None

    for p in doc.paragraphs[sec5_idx + 1 :]:
        has_drawing = "drawing" in p._p.xml and "blip" in p._p.xml
        if has_drawing and img_pPr_tpl is None:
            pPr = p._p.find(qn("w:pPr"))
            if pPr is not None:
                img_pPr_tpl = copy.deepcopy(pPr)
        elif (not has_drawing) and p.text.strip() and cap_pPr_tpl is None:
            pPr = p._p.find(qn("w:pPr"))
            if pPr is not None:
                cap_pPr_tpl = copy.deepcopy(pPr)
            if p.runs:
                rPr = p.runs[0]._r.find(qn("w:rPr"))
                if rPr is not None:
                    cap_rPr_tpl = copy.deepcopy(rPr)
        if img_pPr_tpl is not None and cap_pPr_tpl is not None:
            break

    if img_pPr_tpl is None:
        img_pPr_tpl = parse_xml(DEFAULT_IMG_PPR_XML)
    else:
        # 去掉图片段落缩进使其严格居中，并开启 keepNext 防止图注跨页分离
        ind = img_pPr_tpl.find(qn("w:ind"))
        if ind is not None:
            img_pPr_tpl.remove(ind)
        jc = img_pPr_tpl.find(qn("w:jc"))
        if jc is not None:
            jc.set(qn("w:val"), "center")
        else:
            jc = OxmlElement("w:jc")
            jc.set(qn("w:val"), "center")
            img_pPr_tpl.append(jc)
        kn = img_pPr_tpl.find(qn("w:keepNext"))
        if kn is not None:
            kn.set(qn("w:val"), "1")
        else:
            kn = OxmlElement("w:keepNext")
            kn.set(qn("w:val"), "1")
            img_pPr_tpl.insert(0, kn)

    if cap_pPr_tpl is None:
        cap_pPr_tpl = parse_xml(DEFAULT_CAP_PPR_XML)
    if cap_rPr_tpl is None:
        cap_rPr_tpl = parse_xml(DEFAULT_SONG_14PT_RPR_XML)

    # 删除旧照片和旧图注
    for p in list(doc.paragraphs[sec5_idx + 1 :]):
        remove_paragraph(p)

    width_cm = float(cfg.get("image_width_cm", 11.0))
    height_cm = float(cfg.get("image_height_cm", 9.0))
    prefix = cfg.get("project_prefix", "攀西特工程2标")

    inserted_imgs = 0
    for rec in station_records:
        caption = build_station_caption(rec, prefix)
        rec["caption"] = caption

        if rec.get("img_bytes"):
            p_img = doc.add_paragraph()
            apply_pPr(p_img, img_pPr_tpl)
            run_img = p_img.add_run()
            run_img.add_picture(
                io.BytesIO(rec["img_bytes"]),
                width=Cm(width_cm),
                height=Cm(height_cm),
            )
            inserted_imgs += 1

        p_cap = doc.add_paragraph()
        apply_pPr(p_cap, cap_pPr_tpl)
        run_cap = p_cap.add_run(caption)
        apply_rPr(run_cap, cap_rPr_tpl)

    logs.append(
        f"已更新“五、施工现场照片”：共插入 {inserted_imgs} 张照片（{width_cm}cm×{height_cm}cm）及 {len(station_records)} 条图注。"
    )
    return logs


def clean_unused_docx_media(docx_path: str) -> int:
    """
    Remove unreferenced old images from word/media/ and word/_rels/document.xml.rels
    so reusing yesterday's report as template never bloats file size.
    """
    tmp_path = docx_path + ".clean.tmp"
    removed_count = 0

    with zipfile.ZipFile(docx_path, "r") as zin:
        doc_xml = zin.read("word/document.xml").decode("utf-8", errors="ignore")
        # 收集所有 xml（正文、页眉、页脚）中引用的 rId
        used_rids = set(re.findall(r'r:(?:embed|id|link)="([^"]+)"', doc_xml))
        other_media_refs = set()
        for name in zin.namelist():
            if name.startswith("word/_rels/") and name != "word/_rels/document.xml.rels":
                rel_txt = zin.read(name).decode("utf-8", errors="ignore")
                for m in re.findall(r'Target="([^"]*media/[^"]+)"', rel_txt):
                    other_media_refs.add("word/" + m.lstrip("/"))

        rels_name = "word/_rels/document.xml.rels"
        if rels_name not in zin.namelist():
            return 0

        rels_bytes = zin.read(rels_name)
        ET.register_namespace("", "http://schemas.openxmlformats.org/package/2006/relationships")
        rels_root = ET.fromstring(rels_bytes)

        removed_media_paths = set()
        kept_media_paths = set(other_media_refs)

        for rel in list(rels_root):
            rid = rel.attrib.get("Id", "")
            target = rel.attrib.get("Target", "")
            if target.startswith("media/") or "/media/" in target:
                full_media = "word/" + target.lstrip("/")
                if rid not in used_rids:
                    rels_root.remove(rel)
                    removed_media_paths.add(full_media)
                else:
                    kept_media_paths.add(full_media)

        # 只删除确实不再被任何关系引用的媒体文件
        actually_delete = removed_media_paths - kept_media_paths
        if not actually_delete:
            return 0

        new_rels_bytes = ET.tostring(rels_root, encoding="utf-8", xml_declaration=True)

        with zipfile.ZipFile(tmp_path, "w", compression=zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                if item.filename in actually_delete:
                    removed_count += 1
                    continue
                if item.filename == rels_name:
                    zout.writestr(item, new_rels_bytes)
                else:
                    zout.writestr(item, zin.read(item.filename))

    os.replace(tmp_path, docx_path)
    return removed_count


def build_daily_report(
    template_docx: str,
    out_docx: str,
    cfg: dict,
    update_date: bool = False,
    date_str: str = "",
    weather_str: str = "",
    plan_records: list[dict] | None = None,
    weather_images: dict[str, bytes] | None = None,
    station_records: list[dict] | None = None,
) -> list[str]:
    logs = []
    doc = docx.Document(template_docx)

    if update_date and date_str.strip():
        logs.extend(update_dates_and_weather(doc, date_str.strip(), weather_str))

    if plan_records is not None and len(plan_records) > 0:
        logs.extend(update_section3_plan(doc, plan_records))

    if weather_images is not None and len(weather_images) > 0:
        logs.extend(update_section4_weather(doc, weather_images, cfg))

    if station_records is not None and len(station_records) > 0:
        logs.extend(update_section5_photos(doc, station_records, cfg))

    os.makedirs(os.path.dirname(os.path.abspath(out_docx)), exist_ok=True)
    doc.save(out_docx)

    if cfg.get("clean_unused_media", True):
        removed = clean_unused_docx_media(out_docx)
        if removed > 0:
            logs.append(f"已自动清理模板中 {removed} 张旧照片，文档已瘦身。")

    size_mb = os.path.getsize(out_docx) / (1024 * 1024)
    logs.append(f"生成完成：{out_docx}（{size_mb:.2f} MB）")
    return logs
