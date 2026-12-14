# language: Python 3.11+, file: build_timetable_csv.py
# 用途：把课程数据（JSON / 手工列表）生成 WakeUp 课程表可导入的 CSV，表头与 课表模板.xlsx 一致
# 用法：
#   python build_timetable_csv.py                 # 用内置示例生成 课表示例.csv
#   python build_timetable_csv.py -i courses.json -o 我的课表.csv
#   python build_timetable_csv.py -i courses.json --weeks-sep , --delimiter ,
# JSON 格式：[{"name":"高等数学","weekday":1,"start":1,"end":2,"teacher":"小明","place":"逸夫楼201","weeks":"1-5、7-11单、12-16双"}]

from __future__ import annotations

import argparse
import csv
import json
import re
import sys
from pathlib import Path

HEADER = ["课程名称", "星期", "开始节数", "结束节数", "老师", "地点", "周数"]

WEEKDAY_CN = {"一": 1, "二": 2, "三": 3, "四": 4, "五": 5, "六": 6, "日": 7, "天": 7}
WEEKDAY_ALIASES = {
    "mon": 1, "monday": 1, "tue": 2, "tuesday": 2, "wed": 3, "wednesday": 3,
    "thu": 4, "thursday": 4, "fri": 5, "friday": 5, "sat": 6, "saturday": 6,
    "sun": 7, "sunday": 7,
}

_RANGE_RE = re.compile(r"(\d+)\s*(?:[-–—~～至到]\s*(\d+))?")
_PARITY_RE = re.compile(r"[（(]?\s*([单双])\s*[）)]?")


def normalize_weekday(value) -> int:
    """把 星期一 / 周一 / 1 / mon / 一 统一成 1-7。"""
    if isinstance(value, int):
        if 1 <= value <= 7:
            return value
        raise ValueError(f"星期越界: {value}")
    text = str(value).strip().lower()
    for ch, num in WEEKDAY_CN.items():
        if ch in text:
            return num
    if text in WEEKDAY_ALIASES:
        return WEEKDAY_ALIASES[text]
    digits = re.search(r"\d+", text)
    if digits:
        num = int(digits.group())
        if 1 <= num <= 7:
            return num
    raise ValueError(f"无法识别星期: {value!r}")


def _compact(numbers: list[int]) -> list[str]:
    """[1,2,3,7] -> ['1-3', '7']"""
    numbers = sorted(set(numbers))
    parts: list[str] = []
    i = 0
    while i < len(numbers):
        j = i
        while j + 1 < len(numbers) and numbers[j + 1] == numbers[j] + 1:
            j += 1
        parts.append(str(numbers[i]) if j == i else f"{numbers[i]}-{numbers[j]}")
        i = j + 1
    return parts


def normalize_weeks(raw) -> str:
    """周次归一化成 WakeUp 认的写法：1-5、7-11单、12-16双 / 1-16 / 2、5、8"""
    if raw is None:
        return ""
    if isinstance(raw, (list, tuple, set)):
        text = "、".join(str(x) for x in raw)
    else:
        text = str(raw)
    text = text.replace("第", "").replace("周", "").replace("，", "、")
    text = text.replace(";", "、").replace("；", "、").replace("/", "、")
    text = text.replace("（", "(").replace("）", ")")
    text = re.sub(r"\s+", "", text)
    if not text:
        return ""

    tokens = [t for t in re.split(r"[,、]+", text) if t]
    plain: list[str] = []
    odd: list[str] = []
    even: list[str] = []

    for token in tokens:
        parity_match = _PARITY_RE.search(token)
        parity = parity_match.group(1) if parity_match else ""
        if "单双" in token:
            parity = ""
        for lo, hi in _RANGE_RE.findall(token):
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

    # 顺序：全周区间 -> 单周 -> 双周，每个区间都是独立段，段间用顿号（模板同款写法）
    return "、".join(plain + odd + even)


def build_rows(courses: list[dict], weeks_sep: str = "、") -> list[list[str]]:
    rows: list[list[str]] = []
    for index, course in enumerate(courses, start=1):
        name = str(course.get("name") or course.get("课程名称") or "").strip()
        if not name:
            print(f"[skip] 第 {index} 条没有课程名称", file=sys.stderr)
            continue
        weekday = normalize_weekday(course.get("weekday") or course.get("星期"))
        start = int(course.get("start") or course.get("开始节数"))
        end = int(course.get("end") or course.get("结束节数") or start)
        if end < start:
            start, end = end, start
        teacher = str(course.get("teacher") or course.get("老师") or "").strip()
        place = str(course.get("place") or course.get("地点") or "").strip()
        weeks = normalize_weeks(course.get("weeks") or course.get("周数") or "")
        if weeks_sep != "、":
            weeks = weeks.replace("、", weeks_sep)
        rows.append([name, str(weekday), str(start), str(end), teacher, place, weeks])
    return rows


def write_csv(rows: list[list[str]], out_path: Path, delimiter: str = ",") -> None:
    out_path.parent.mkdir(parents=True, exist_ok=True)
    # utf-8-sig：带 BOM，Excel 与手机端导入都不会乱码
    with out_path.open("w", encoding="utf-8-sig", newline="") as fh:
        writer = csv.writer(fh, delimiter=delimiter, quoting=csv.QUOTE_MINIMAL, lineterminator="\r\n")
        writer.writerow(HEADER)
        writer.writerows(rows)


SAMPLE = [
    {"name": "高等数学", "weekday": 1, "start": 1, "end": 2, "teacher": "小明",
     "place": "逸夫楼201", "weeks": "1-5、7-11单、12-16双"},
    {"name": "线性代数", "weekday": 2, "start": 3, "end": 4, "teacher": "小红",
     "place": "理工楼110", "weeks": "1-16"},
    {"name": "大学英语", "weekday": 2, "start": 3, "end": 4, "teacher": "小红",
     "place": "文成楼125", "weeks": "2、5、8"},
]


def main() -> int:
    parser = argparse.ArgumentParser(description="生成 WakeUp 课程表可导入的 CSV")
    parser.add_argument("-i", "--input", help="课程 JSON 文件；省略则用内置示例")
    parser.add_argument("-o", "--output", default="课表示例.csv", help="输出 CSV 路径")
    parser.add_argument("--weeks-sep", default="、", help="周次内部分隔符，默认顿号（与模板一致）")
    parser.add_argument("--delimiter", default=",", help="CSV 列分隔符")
    parser.add_argument("--weeks-compact", action="store_true", help="把 1、2、3 压缩成 1-3")
    args = parser.parse_args()

    if args.input:
        payload = json.loads(Path(args.input).read_text(encoding="utf-8"))
        courses = payload.get("courses", payload) if isinstance(payload, dict) else payload
    else:
        courses = SAMPLE

    if args.weeks_compact:
        for course in courses:
            weeks = course.get("weeks")
            if weeks and re.fullmatch(r"[\d、,，\s]+", str(weeks)):
                numbers = [int(x) for x in re.findall(r"\d+", str(weeks))]
                course["weeks"] = "、".join(_compact(numbers))

    rows = build_rows(courses, weeks_sep=args.weeks_sep)
    out_path = Path(args.output)
    write_csv(rows, out_path, delimiter=args.delimiter)

    for row in rows:
        print(" | ".join(row))
    print(f"\n写入 {len(rows)} 门课程 -> {out_path.resolve()}")
    print(f"表头：{','.join(HEADER)}  编码：UTF-8 BOM  分隔符：{args.delimiter!r}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
