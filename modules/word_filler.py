# -*- coding: utf-8 -*-
"""将挑出的站班会多人合照与图注自动填入 Word 日报模板（100% 兼容现有日报格式）。"""
import copy
import io
from pathlib import Path

import docx
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm


def _remove_paragraph(paragraph):
    p = paragraph._element
    p.getparent().remove(p)


def fill_word_report(records: list, template_docx, out_docx, only_group: bool = False) -> Path:
    """
    定位模板 Word 中的「五、施工现场照片」，清空旧照片并按原样式依次填入最新多人站班会照片与图注。
    """
    valid = [
        r for r in records
        if r.get("picked_bytes") and (not only_group or r.get("picked_info", {}).get("is_group"))
    ]
    if not valid:
        raise RuntimeError("没有可填入 Word 日报的照片记录。")

    doc = docx.Document(str(template_docx))
    sec5_idx = None
    for i, p in enumerate(doc.paragraphs):
        if "五、施工现场照片" in p.text or "施工现场照片" in p.text:
            sec5_idx = i
            break
    if sec5_idx is None:
        raise RuntimeError("未在模板 Word 中找到「五、施工现场照片」标题。")

    img_pPr_template = None
    cap_pPr_template = None
    cap_rPr_template = None

    if sec5_idx + 1 < len(doc.paragraphs):
        sample_img_p = doc.paragraphs[sec5_idx + 1]
        pPr = sample_img_p._p.find(qn("w:pPr"))
        if pPr is not None:
            img_pPr_template = copy.deepcopy(pPr)
            ind = img_pPr_template.find(qn("w:ind"))
            if ind is not None:
                img_pPr_template.remove(ind)
            kn = img_pPr_template.find(qn("w:keepNext"))
            if kn is not None:
                kn.set(qn("w:val"), "1")
            else:
                kn = OxmlElement("w:keepNext")
                img_pPr_template.insert(0, kn)

    if sec5_idx + 2 < len(doc.paragraphs):
        sample_cap_p = doc.paragraphs[sec5_idx + 2]
        pPr = sample_cap_p._p.find(qn("w:pPr"))
        if pPr is not None:
            cap_pPr_template = copy.deepcopy(pPr)
        if sample_cap_p.runs:
            rPr = sample_cap_p.runs[0]._r.find(qn("w:rPr"))
            if rPr is not None:
                cap_rPr_template = copy.deepcopy(rPr)

    for p in list(doc.paragraphs[sec5_idx + 1 :]):
        _remove_paragraph(p)

    for rec in valid:
        p_img = doc.add_paragraph()
        if img_pPr_template is not None:
            old_pPr = p_img._p.find(qn("w:pPr"))
            if old_pPr is not None:
                p_img._p.remove(old_pPr)
            p_img._p.insert(0, copy.deepcopy(img_pPr_template))
        run_img = p_img.add_run()
        run_img.add_picture(io.BytesIO(rec["picked_bytes"]), width=Cm(11.0), height=Cm(9.0))

        p_cap = doc.add_paragraph()
        if cap_pPr_template is not None:
            old_pPr = p_cap._p.find(qn("w:pPr"))
            if old_pPr is not None:
                p_cap._p.remove(old_pPr)
            p_cap._p.insert(0, copy.deepcopy(cap_pPr_template))
        run_cap = p_cap.add_run(rec["caption"])
        if cap_rPr_template is not None:
            old_rPr = run_cap._r.find(qn("w:rPr"))
            if old_rPr is not None:
                run_cap._r.remove(old_rPr)
            run_cap._r.insert(0, copy.deepcopy(cap_rPr_template))

    out = Path(out_docx)
    out.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out))
    return out
