# language: Python 3.11+, file: xlsx2wakeup_csv.py
# 用途：把教务系统导出的 xlsx 课表（清单型或格子型）转成 WakeUp 可导入的 CSV
# 用法：
#   python xlsx2wakeup_csv.py 课表.xlsx -o 课表_wakeup.csv
#   python xlsx2wakeup_csv.py 课表.xlsx --sheet Sheet1 --header-row 3
#   python xlsx2wakeup_csv.py "C:\Users\admin\Downloads\课表模板.xlsx"

from __future__ import annotations

import argparse
import csv
import re
import sys
from pathlib import Path

from openpyxl import load_workbook

HEADER = ["课程名称", "星期", "开始节数", "结束节数", "老师", "地点", "周数"]

WEEKDAY_CN = {"一": 1, "二": 2, "三": 3, "四": 4, "五": 5, "六": 6, "日": 7, "天": 7}
BUILDING_RE = re.compile(r"(楼|室|馆|场|中心|机房|实验|校区|教学楼|体育场|礼堂)")
CN_NUM = {"一": 1, "二": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7, "八": 8, "九": 9, "十": 10}

COLUMN_ALIASES = {
    "name": ("课程名称", "课程名", "课程", "名称", "科目"),
    "weekday": ("星期", "周几", "上课星期", "周"),
    "start": ("开始节数", "开始节次", "起始节次", "起始节数", "开始", "起节"),
    "end": ("结束节数", "结束节次", "终止节次", "结束", "止节"),
    "teacher": ("老师", "教师", "任课教师", "授课教师"),
    "place": ("地点", "上课地点", "教室", "上课教室", "场地"),
    "weeks": ("周数", "周次", "上课周次", "教学周"),
}


def clean(value) -> str:
    if value is None:
        return ""
    return re.sub(r"[ \t]+", " ", str(value).replace("\u00a0", " ")).strip()


def weekday_of(text: str) -> int:
    text = clean(text)
    m = re.search(r"(?:星期|周)\s*([一二三四五六日天])", text)
    if m:
        return WEEKDAY_CN[m.group(1)]
    m = re.fullmatch(r"[1-7]", text)
    if m:
        return int(text)
    m = re.search(r"(mon|tue|wed|thu|fri|sat|sun)", text, re.I)
    if m:
        return ["mon", "tue", "wed", "thu", "fri", "sat", "sun"].index(m.group(1).lower()) + 1
    return 0


def sections_of(text: str) -> tuple[int, int] | None:
    text = clean(text)
    nums = [int(n) for n in re.findall(r"\d{1,2}", text) if 1 <= int(n) <= 20]
    if nums:
        return min(nums), max(nums)
    m = re.search(r"第([一二三四五六七八九十]{1,3})\s*大?节", text)
    if m and m.group(1) in CN_NUM:
        n = CN_NUM[m.group(1)]
        return n * 2 - 1, n * 2
    return None


def normalize_weeks(raw) -> str:
    text = clean(raw).replace("第", "").replace("周", "")
    text = re.sub(r"[，；;/]", "、", text).replace("（", "(").replace("）", ")")
    text = re.sub(r"\s+", "", text)
    if not text:
        return ""
    plain: list[str] = []
    odd: list[str] = []
    even: list[str] = []
    for token in [t for t in re.split(r"[,、]+", text) if t]:
        parity = ""
        if "单" in token and "单双" not in token:
            parity = "单"
        if "双" in token and "单双" not in token:
            parity = "双"
        for lo, hi in re.findall(r"(\d{1,2})\s*(?:[-–—~～至到]\s*(\d{1,2}))?", token):
            if not lo:
                continue
            start = int(lo)
            end = int(hi) if hi else start
            if end < start:
                start, end = end, start
            piece = str(start) if start == end else f"{start}-{end}"
            if parity == "单":
                odd.append(piece + "单")
            elif parity == "双":
                even.append(piece + "双")
            else:
                plain.append(piece)
    ordered = list(dict.fromkeys(plain)) + list(dict.fromkeys(odd)) + list(dict.fromkeys(even))
    return "、".join(ordered)


def parse_cell_text(text: str) -> dict:
    lines = [clean(line) for line in str(text or "").split("\n")]
    lines = [line for line in lines if line]
    out = {"name": "", "teacher": "", "place": "", "weeks": "", "sections": None}
    leftovers: list[str] = []

    for line in lines:
        section_hit = re.search(r"[\[【(（]\s*(\d{1,2})\s*[-–—~至到]\s*(\d{1,2})\s*节?\s*[\]】)）]", line)
        if section_hit and not out["sections"]:
            out["sections"] = (int(section_hit.group(1)), int(section_hit.group(2)))

        teacher_hit = re.search(r"(?:任课教师|授课教师|老师|教师)\s*[:：]\s*(.+)$", line)
        place_hit = re.search(r"(?:上课地点|上课教室|地点|教室)\s*[:：]\s*(.+)$", line)
        week_hit = re.search(r"(?:周次|周数)\s*[:：]?\s*(.+)$", line)

        if teacher_hit and not out["teacher"]:
            out["teacher"] = clean(teacher_hit.group(1))
            continue
        if place_hit and not out["place"]:
            out["place"] = clean(place_hit.group(1))
            continue
        if week_hit and not out["weeks"]:
            out["weeks"] = clean(week_hit.group(1))
            continue
        if not out["weeks"] and re.fullmatch(r"[\d\-–—~～,，、()（）单双周\s]+", line) and re.search(r"\d", line):
            out["weeks"] = line
            continue
        if re.fullmatch(r"\d{1,2}([-–—~]\d{1,2})?节", line):
            continue
        leftovers.append(line)

    if not out["weeks"]:
        holders = re.findall(r"\d{1,2}(?:\s*[-–—~～]\s*\d{1,2})?\s*(?:单|双)?\s*周?", str(text or ""))
        holders = [h for h in holders if re.search(r"[-单双]", h)]
        if holders:
            out["weeks"] = max(holders, key=len)

    for line in leftovers:
        if not out["name"]:
            out["name"] = re.sub(r"^课程\s*[:：]\s*", "", line)
            continue
        if not out["place"] and BUILDING_RE.search(line):
            out["place"] = line
            continue
        if not out["teacher"] and len(line) <= 12 and not re.search(r"\d", line):
            out["teacher"] = line
            continue
        if not out["place"]:
            out["place"] = line
    return out


def expand_merged(ws) -> list[list]:
    """把合并单元格的值铺到整个范围，返回二维表。"""
    matrix = [[cell.value for cell in row] for row in ws.iter_rows()]
    for merged in ws.merged_cells.ranges:
        top_left = ws.cell(row=merged.min_row, column=merged.min_col).value
        for r in range(merged.min_row - 1, min(merged.max_row, len(matrix))):
            for c in range(merged.min_col - 1, min(merged.max_col, len(matrix[r]) if r < len(matrix) else 0)):
                if r < len(matrix) and c < len(matrix[r]):
                    matrix[r][c] = top_left
    return matrix


def find_header(matrix: list[list], forced: int | None) -> tuple[int, dict[str, int]]:
    if forced is not None:
        row_index = forced - 1
    else:
        row_index = -1
        for i, row in enumerate(matrix[:20]):
            texts = [clean(v) for v in row]
            joined = "".join(texts)
            if ("课程" in joined or "科目" in joined) and re.search(r"星期|周[一二三四五六日天]|周几", joined):
                row_index = i
                break
    if row_index < 0 or row_index >= len(matrix):
        return -1, {}
    mapping: dict[str, int] = {}
    for col, value in enumerate(matrix[row_index]):
        text = clean(value)
        if not text:
            continue
        for key, aliases in COLUMN_ALIASES.items():
            if key in mapping:
                continue
            if any(alias == text or (len(alias) >= 2 and alias in text) for alias in aliases):
                mapping[key] = col
                break
    return row_index, mapping


def rows_from_list_sheet(matrix: list[list], header_index: int, mapping: dict[str, int]) -> list[dict]:
    courses = []
    for row in matrix[header_index + 1:]:
        def get(key: str) -> str:
            col = mapping.get(key)
            if col is None or col >= len(row):
                return ""
            return clean(row[col])

        name = get("name")
        if not name or name in ("课程名称", "合计", "备注"):
            continue
        weekday_text, start_text, end_text = get("weekday"), get("start"), get("end")
        if not weekday_text or not start_text:
            continue
        weekday = weekday_of(weekday_text)
        if not 1 <= weekday <= 7:
            continue
        start_match = re.search(r"\d{1,2}", start_text)
        end_match = re.search(r"\d{1,2}", end_text)
        start = int(start_match.group()) if start_match else 1
        end = int(end_match.group()) if end_match else start
        courses.append({
            "name": name, "weekday": weekday, "start": start, "end": end,
            "teacher": get("teacher"), "place": get("place"), "weeks": normalize_weeks(get("weeks")),
        })
    return courses


def rows_from_grid_sheet(matrix: list[list], header_index: int) -> list[dict]:
    """格子型：列是星期、行是节次。"""
    header = matrix[header_index]
    col_to_weekday: dict[int, int] = {}
    for col, value in enumerate(header):
        weekday = weekday_of(clean(value))
        if weekday:
            col_to_weekday[col] = weekday
    if not col_to_weekday:
        return []

    row_to_sections: dict[int, tuple[int, int]] = {}
    seq = 0
    for r in range(header_index + 1, len(matrix)):
        label = next((clean(v) for v in matrix[r][:2] if clean(v)), "")
        seq += 1
        row_to_sections[r] = sections_of(label) or (seq * 2 - 1, seq * 2)

    courses = []
    for r in range(header_index + 1, len(matrix)):
        for col, weekday in col_to_weekday.items():
            if col >= len(matrix[r]):
                continue
            text = clean(matrix[r][col])
            if not text:
                continue
            parsed = parse_cell_text(matrix[r][col])
            if not parsed["name"]:
                continue
            start, end = parsed["sections"] or row_to_sections[r]
            courses.append({
                "name": parsed["name"], "weekday": weekday, "start": start, "end": end,
                "teacher": parsed["teacher"], "place": parsed["place"], "weeks": normalize_weeks(parsed["weeks"]),
            })
    return courses


def dedupe(courses: list[dict]) -> list[dict]:
    merged: dict[tuple, dict] = {}
    for course in courses:
        key = (course["name"], course["weekday"], course["start"], course["end"], course["teacher"], course["place"])
        if key in merged:
            merged[key]["weeks"] = "、".join(x for x in (merged[key]["weeks"], course["weeks"]) if x)
        else:
            merged[key] = dict(course)
    for course in merged.values():
        course["weeks"] = normalize_weeks(course["weeks"])
    return list(merged.values())


def main() -> int:
    parser = argparse.ArgumentParser(description="xlsx 课表 → WakeUp CSV")
    parser.add_argument("input", help="xlsx 路径")
    parser.add_argument("-o", "--output", default=None, help="输出 CSV；默认与输入同名")
    parser.add_argument("--sheet", default=None, help="工作表名；默认第一个")
    parser.add_argument("--header-row", type=int, default=None, help="表头行号（1 起）")
    args = parser.parse_args()

    path = Path(args.input)
    if not path.exists():
        print(f"找不到文件：{path}", file=sys.stderr)
        return 2
    workbook = load_workbook(path, data_only=True)
    ws = workbook[args.sheet] if args.sheet else workbook.worksheets[0]
    matrix = expand_merged(ws)

    header_index, mapping = find_header(matrix, args.header_row)
    courses: list[dict] = []
    if header_index >= 0 and {"name", "weekday", "start"} <= set(mapping):
        courses = rows_from_list_sheet(matrix, header_index, mapping)
        print(f"[清单型] 表头第 {header_index + 1} 行，列映射 {mapping}")
    else:
        grid_header = next((i for i, row in enumerate(matrix[:20])
                            if any(weekday_of(clean(v)) for v in row)), -1)
        if grid_header < 0:
            print("既不像清单型也不像格子型课表，用 --header-row 指定表头行再试", file=sys.stderr)
            return 1
        courses = rows_from_grid_sheet(matrix, grid_header)
        print(f"[格子型] 表头第 {grid_header + 1} 行")

    courses = dedupe(courses)
    if not courses:
        print("没解析出课程", file=sys.stderr)
        return 1

    out_path = Path(args.output) if args.output else path.with_suffix(".csv")
    with out_path.open("w", encoding="utf-8-sig", newline="") as fh:
        writer = csv.writer(fh, quoting=csv.QUOTE_MINIMAL, lineterminator="\r\n")
        writer.writerow(HEADER)
        for course in courses:
            writer.writerow([course["name"], course["weekday"], course["start"], course["end"],
                             course["teacher"], course["place"], course["weeks"]])

    for course in courses:
        print(" | ".join(str(course[k]) for k in ("name", "weekday", "start", "end", "teacher", "place", "weeks")))
    print(f"\n写入 {len(courses)} 门课程 -> {out_path.resolve()}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
