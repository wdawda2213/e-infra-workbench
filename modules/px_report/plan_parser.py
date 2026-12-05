import csv
import os
import re

import openpyxl


def clean_person_name(val) -> str:
    """Extract clean Chinese/text name, stripping phone numbers, digits, newlines, spaces."""
    s = str(val or "").strip()
    if not s:
        return ""
    # 去掉所有数字、横杠、换行、空格、括号内电话等
    s = re.sub(r"[\d\-\+\s\r\n]+", "", s)
    # 去掉可能残留的冒号或符号
    s = re.sub(r"[()（）:：,，;；/\\]+", "", s)
    return s.strip()


def clean_count(val) -> str:
    s = str(val or "").strip()
    m = re.search(r"\d+", s)
    return m.group(0) if m else ""


def clean_content(val) -> str:
    s = str(val or "").strip()
    if not s:
        return ""
    # 合并换行
    s = re.sub(r"[\r\n]+", "", s)
    # 塔号间的英文逗号转顿号
    s = re.sub(r"([0-9A-Za-z]),\s*([12][LR]\d{3})", r"\1、\2", s)
    # 去掉多余空格（例如 "大于等于 5 m 小 于 16 m的" -> "大于等于5m小于16m的"）
    s = re.sub(r"\s+", "", s)
    # 去掉末尾多余句号
    s = s.rstrip("。.")
    return s


def infer_work_type(content: str, team_code: str = "") -> str:
    if "索道架设" in content:
        return "索道架设施工"
    if "索道" in content or "索道" in team_code:
        return "索道运输施工"
    if "灌注桩" in content:
        return "灌注桩基础施工"
    if "挖孔基础" in content or "人工开挖" in content or "机械开挖" in content:
        return "人工挖孔基础施工"
    if "混凝土浇筑" in content:
        return "混凝土浇筑施工"
    if "钢筋" in content or "声测管" in content or "深测管" in content:
        return "钢筋绑扎施工"
    return "施工作业"


def build_plan_line(rec: dict) -> str:
    people_parts = []
    if rec.get("fzr"):
        people_parts.append(f"工作负责人：{rec['fzr']}")
    if rec.get("aqy"):
        people_parts.append(f"安全员：{rec['aqy']}")
    if rec.get("jsy"):
        people_parts.append(f"技术员：{rec['jsy']}")
    people_str = "、".join(people_parts)

    count_str = f"施工人数{rec['count']}人。" if rec.get("count") else ""
    content = rec.get("content", "").rstrip("。.")
    return f"{rec['seq']}.{rec['work_type']}：{content}。{count_str}{people_str}。"


def _read_table_rows(file_path: str) -> list[list]:
    ext = os.path.splitext(file_path)[1].lower()
    if ext == ".csv":
        for enc in ("utf-8-sig", "gb18030", "utf-8"):
            try:
                with open(file_path, "r", encoding=enc, newline="") as f:
                    return list(csv.reader(f))
            except UnicodeDecodeError:
                continue
        raise ValueError("无法识别 CSV 文件编码")

    if ext == ".xls":
        import xlrd

        wb = xlrd.open_workbook(file_path)
        ws = wb.sheet_by_index(0)
        rows = []
        for r in range(ws.nrows):
            rows.append([ws.cell_value(r, c) for c in range(ws.ncols)])
        return rows

    # 默认 .xlsx / .xlsm
    wb = openpyxl.load_workbook(file_path, data_only=True)
    ws = wb.active
    rows = []
    for r in range(1, ws.max_row + 1):
        rows.append([ws.cell(r, c).value for c in range(1, ws.max_column + 1)])
    return rows


def _find_plan_header(rows: list[list]) -> tuple[int, dict[str, int]]:
    """Find 0-based header row index and 0-based column index map."""
    for r_idx, row in enumerate(rows[:10]):
        cols = {}
        for c_idx, val in enumerate(row):
            text = re.sub(r"\s+", "", str(val or ""))
            if not text:
                continue
            if "序号" in text:
                cols["seq"] = c_idx
            elif "班组编号" in text:
                cols["team_code"] = c_idx
            elif "施工班组" in text:
                cols.setdefault("team_name", c_idx)
            elif "分包单位" in text:
                cols["unit"] = c_idx
            elif "工作负责人" in text or "负责人" in text:
                cols.setdefault("fzr", c_idx)
            elif "安全员" in text:
                cols.setdefault("aqy", c_idx)
            elif "技术员" in text:
                cols.setdefault("jsy", c_idx)
            elif "明日施工人数" in text or "施工人数" in text:
                cols["count"] = c_idx
            elif "施工内容" in text or "作业内容" in text:
                cols.setdefault("content", c_idx)
        if "fzr" in cols and "content" in cols:
            # 兜底人数列
            if "count" not in cols:
                for c_idx, val in enumerate(row):
                    if "人数" in str(val or ""):
                        cols["count"] = c_idx
                        break
            return r_idx, cols

    # 默认按用户示例列顺序回退（0-based）
    return 1, {
        "seq": 0,
        "team_name": 1,
        "team_code": 2,
        "unit": 3,
        "fzr": 4,
        "aqy": 5,
        "jsy": 6,
        "count": 7,
        "content": 9,
    }


def parse_plan_excel(file_path: str) -> list[dict]:
    """Parse tomorrow construction plan Excel/CSV into formatted records."""
    rows = _read_table_rows(file_path)
    header_idx, cols = _find_plan_header(rows)

    def get_val(row, key):
        idx = cols.get(key)
        if idx is None or idx >= len(row):
            return ""
        return row[idx]

    records = []
    for row in rows[header_idx + 1 :]:
        content = clean_content(get_val(row, "content"))
        fzr = clean_person_name(get_val(row, "fzr"))
        if not content and not fzr:
            continue

        # 跳过合计行
        seq_raw = str(get_val(row, "seq") or "").strip()
        if "合计" in seq_raw or "总计" in seq_raw or "合计" in str(get_val(row, "team_name") or ""):
            continue

        team_code = str(get_val(row, "team_code") or "").strip()
        aqy = clean_person_name(get_val(row, "aqy"))
        jsy = clean_person_name(get_val(row, "jsy"))
        count = clean_count(get_val(row, "count"))
        work_type = infer_work_type(content, team_code)

        # 序号重新按 1, 2, 3... 连续编号，避免原表中间删行导致跳号
        seq_num = len(records) + 1

        warnings = []
        if not fzr:
            warnings.append("缺工作负责人")
        if not aqy:
            warnings.append("缺安全员")
        if not jsy:
            warnings.append("缺技术员")
        if not count:
            warnings.append("缺人数")

        rec = {
            "seq": seq_num,
            "work_type": work_type,
            "content": content,
            "count": count,
            "fzr": fzr,
            "aqy": aqy,
            "jsy": jsy,
            "team_code": team_code,
            "warning": "；".join(warnings),
        }
        rec["text"] = build_plan_line(rec)
        records.append(rec)

    return records
