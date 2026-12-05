import datetime
import io
import re
import zipfile
import xml.etree.ElementTree as ET

import openpyxl
from PIL import Image, ImageOps

from .config import resolve_units


def normalize_image_bytes(raw_bytes: bytes) -> bytes:
    """Fix EXIF orientation so phone photos always appear upright in Word."""
    try:
        im = Image.open(io.BytesIO(raw_bytes))
        exif = im.getexif()
        orient = exif.get(274) if exif else None
        if orient and orient != 1:
            im = ImageOps.exif_transpose(im)
            buf = io.BytesIO()
            fmt = im.format or "JPEG"
            if fmt.upper() == "JPEG" and im.mode not in ("RGB", "L"):
                im = im.convert("RGB")
            im.save(buf, format=fmt, quality=92)
            return buf.getvalue()
    except Exception:
        pass
    return raw_bytes


def load_cellimages_map(xlsx_path: str) -> dict[str, bytes]:
    """Load WPS DISPIMG ID -> image bytes from xl/cellimages.xml."""
    id_to_bytes: dict[str, bytes] = {}
    with zipfile.ZipFile(xlsx_path, "r") as z:
        names = set(z.namelist())
        if "xl/cellimages.xml" not in names or "xl/_rels/cellimages.xml.rels" not in names:
            return id_to_bytes

        ci_xml = z.read("xl/cellimages.xml")
        ci_rels = z.read("xl/_rels/cellimages.xml.rels")

        rels_root = ET.fromstring(ci_rels)
        rid_to_target = {
            rel.attrib["Id"]: rel.attrib["Target"]
            for rel in rels_root
            if "Id" in rel.attrib and "Target" in rel.attrib
        }

        ci_root = ET.fromstring(ci_xml)
        for elem in ci_root:
            name = None
            embed = None
            for sub in elem.iter():
                tag = sub.tag.split("}")[-1]
                if tag == "cNvPr" and "name" in sub.attrib:
                    name = sub.attrib["name"]
                if tag == "blip":
                    for k, v in sub.attrib.items():
                        if k.endswith("embed"):
                            embed = v
            if name and embed and embed in rid_to_target:
                target = rid_to_target[embed].lstrip("/")
                if not target.startswith("xl/"):
                    target = "xl/" + target
                if target in names:
                    id_to_bytes[name] = normalize_image_bytes(z.read(target))
    return id_to_bytes


def load_floating_row_images(xlsx_path: str) -> dict[int, bytes]:
    """Fallback: load openpyxl anchored floating images mapped by 1-based Excel row."""
    row_to_bytes: dict[int, bytes] = {}
    try:
        wb = openpyxl.load_workbook(xlsx_path, data_only=False)
        ws = wb.active
        for img in getattr(ws, "_images", []):
            anchor = getattr(img, "anchor", None)
            row_idx = None
            if hasattr(anchor, "_from") and hasattr(anchor._from, "row"):
                row_idx = anchor._from.row + 1
            if row_idx is not None and row_idx not in row_to_bytes:
                row_to_bytes[row_idx] = normalize_image_bytes(img._data())
    except Exception:
        pass
    return row_to_bytes


def extract_role_name(people_text: str, role_name: str) -> str:
    """Robustly extract person name before role label, tolerating missing brackets/colons."""
    pattern = rf"[:：\s]*([^、,，;\n(（:：]+?)[(（]?{role_name}[)）]?"
    m = re.search(pattern, people_text)
    if m:
        return m.group(1).strip()
    return ""


def parse_excel_date(val) -> str:
    if isinstance(val, datetime.datetime):
        return val.strftime("%Y-%m-%d")
    if isinstance(val, datetime.date):
        return val.strftime("%Y-%m-%d")
    if isinstance(val, (int, float)) and 30000 < val < 80000:
        base = datetime.date(1899, 12, 30)
        d = base + datetime.timedelta(days=int(val))
        return d.strftime("%Y-%m-%d")
    s = str(val or "").strip()
    m = re.search(r"(\d{4})[-/年.](\d{1,2})[-/月.](\d{1,2})", s)
    if m:
        return f"{int(m.group(1)):04d}-{int(m.group(2)):02d}-{int(m.group(3)):02d}"
    return ""


def build_station_caption(rec: dict, project_prefix: str = "攀西特工程2标") -> str:
    return (
        f"{project_prefix}{rec['unit']}-{rec['fzr']}-{rec['banzu']}{rec['towers']}"
        f"施工现场站班会，施工班组长{rec['fzr']}、安全员{rec['aqy']}、技术员{rec['jsy']}"
    )


def find_header_columns(ws) -> tuple[int, dict[str, int]]:
    """Detect header row and column indices (1-based) by header keywords."""
    for r in range(1, min(10, ws.max_row + 1)):
        cols = {}
        for c in range(1, ws.max_column + 1):
            text = str(ws.cell(r, c).value or "").strip()
            if not text:
                continue
            if "序号" in text:
                cols["seq"] = c
            elif "项目名称" in text or "作业" == text:
                cols.setdefault("proj", c)
            elif "时间" in text or "日期" in text:
                cols.setdefault("date", c)
            elif "照片" in text or "图片" in text:
                cols.setdefault("photo", c)
            elif "姓名" in text or "人员" in text:
                cols.setdefault("people", c)
        if "proj" in cols and "people" in cols:
            cols.setdefault("seq", 1)
            cols.setdefault("photo", 5)
            cols.setdefault("date", 4)
            return r, cols
    # 默认回退到标准列序
    return 2, {"seq": 1, "proj": 2, "date": 4, "photo": 5, "people": 6}


def parse_station_excel(xlsx_path: str, cfg: dict) -> tuple[list[dict], str]:
    """
    Parse station meeting Excel file.
    Returns: (records_list, detected_date_str)
    """
    id_to_bytes = load_cellimages_map(xlsx_path)
    floating_row_bytes = load_floating_row_images(xlsx_path)

    wb = openpyxl.load_workbook(xlsx_path, data_only=False)
    ws = wb.active
    header_row, cols = find_header_columns(ws)

    suodao_set = set(s.strip() for s in cfg.get("suodao_leaders", []) if s.strip())
    prefix = cfg.get("project_prefix", "攀西特工程2标")

    records = []
    detected_date = ""

    for r in range(header_row + 1, ws.max_row + 1):
        seq = ws.cell(r, cols["seq"]).value
        proj = str(ws.cell(r, cols["proj"]).value or "").strip()
        people = str(ws.cell(r, cols["people"]).value or "").strip()
        if not proj and not people:
            continue

        date_str = parse_excel_date(ws.cell(r, cols["date"]).value)
        if date_str and not detected_date:
            detected_date = date_str

        # 提取塔号（保留 1L071~1L072 范围形式并去重保序）
        raw_towers = re.findall(r"[12][LR]\d{3}(?:[~～\-－][12][LR]\d{3})?", proj)
        tower_exprs = list(dict.fromkeys(raw_towers))
        tower_str = "、".join(tower_exprs)

        single_towers = re.findall(r"[12][LR]\d{3}", proj)
        unit_str, is_cross, unit_note = resolve_units(single_towers, cfg)

        fzr = extract_role_name(people, "工作负责人")
        jsy = extract_role_name(people, "班组技术员")
        aqy = extract_role_name(people, "班组安全员")

        banzu = "索道班" if fzr in suodao_set else "基础班"

        # 提取图片
        img_formula = str(ws.cell(r, cols["photo"]).value or "")
        img_m = re.search(r"ID_[A-Za-z0-9]+", img_formula)
        img_bytes = None
        if img_m and img_m.group(0) in id_to_bytes:
            img_bytes = id_to_bytes[img_m.group(0)]
        elif r in floating_row_bytes:
            img_bytes = floating_row_bytes[r]

        warnings = []
        if unit_note:
            warnings.append(unit_note)
        if not fzr:
            warnings.append("缺工作负责人")
        if not aqy:
            warnings.append("缺安全员")
        if not jsy:
            warnings.append("缺技术员")
        if img_bytes is None:
            warnings.append("未提取到图片")

        rec = {
            "seq": seq if seq is not None else len(records) + 1,
            "unit": unit_str,
            "fzr": fzr,
            "aqy": aqy,
            "jsy": jsy,
            "banzu": banzu,
            "towers": tower_str,
            "img_bytes": img_bytes,
            "is_cross": is_cross,
            "warning": "；".join(warnings),
            "date": date_str,
        }
        rec["caption"] = build_station_caption(rec, prefix)
        records.append(rec)

    return records, detected_date
