# language: Python 3.11+, file: docx2wakeup.py
# 用途：把教务系统导出的 Word 课表（格子型 + vMerge 跨节）转成
#       ① 课表模板.xlsx 同结构的 xlsx  ② WakeUp 课程表可导入的 csv
# 用法：
#   python docx2wakeup.py 学生课表.docx
#   python docx2wakeup.py 学生课表.docx -o 我的课表
#   python docx2wakeup.py 学生课表.docx --csv-only
#
# 解析依据：
#   - 表头行含「星期一…星期日」，列 → 星期
#   - 每行第 0 列含「第N节」，行 → 节次
#   - 单元格 vMerge=restart / continue 决定跨几节
#   - 单元格文本按 w:br 切行；含「[编号] X.X学分」的行开一门新课
#   - 课程块内的「周次[性质] 教师 地点」行各算一个上课时段

from __future__ import annotations

import argparse
import csv
import json
import re
import sys
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font

HEADER = ["课程名称", "星期", "开始节数", "结束节数", "老师", "地点", "周数"]
COLUMN_WIDTHS = {"A": 21.16, "B": 13.5, "C": 13.33, "D": 10.83, "E": 13.5, "F": 17.5, "G": 35.33, "H": 10.83}

WEEKDAY_CN = {"一": 1, "二": 2, "三": 3, "四": 4, "五": 5, "六": 6, "日": 7, "天": 7}
SECTION_RE = re.compile(r"第\s*(\d{1,2})\s*节")
# 周次串：1-16周 / 6-12周(双) / 2周,4-7周,9-16周
WEEKS_RE = re.compile(r"(?:\d{1,2}(?:\s*[-–—~～]\s*\d{1,2})?\s*周(?:\s*[（(]\s*[单双]\s*[）)])?\s*[,，、]?\s*)+")
COURSE_RE = re.compile(r"^(?P<name>.+?)\s*[\[【](?P<code>\d{6,})[\]】]\s*(?P<credit>[\d.]+\s*学分)?\s*(?P<rest>.*)$")
SLOT_RE = re.compile(r"^(?P<weeks>" + WEEKS_RE.pattern + r")\s*(?:[\[【](?P<kind>[^\]】]*)])?\s*(?P<tail>.*)$")
TEACHER_RE = re.compile(r"^[\u4e00-\u9fa5·]{2,6}$")


def clean(text) -> str:
    return re.sub(r"[ \t\u00a0]+", " ", str(text or "")).strip()


def normalize_weeks(raw: str) -> str:
    """1-16周 → 1-16；6-12周(双) → 6-12双；2周,4-7周 → 2、4-7"""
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


def cell_lines(tc) -> list[str]:
    """w:p 内的 w:t / w:br / w:tab 还原成文本行"""
    lines: list[str] = []
    for para in tc.findall(qn("w:p")):
        buffer: list[str] = []

        def walk(node):
            for child in node:
                tag = child.tag.split("}")[-1]
                if tag == "t":
                    buffer.append(child.text or "")
                elif tag in ("br", "cr"):
                    lines.append("".join(buffer))
                    buffer.clear()
                elif tag == "tab":
                    buffer.append(" ")
                else:
                    walk(child)

        walk(para)
        lines.append("".join(buffer))
    return [line.strip() for line in lines if line.strip()]


def merge_state(tc) -> str | None:
    """restart / continue / None —— 注意本文件存在多个 w:tcPr 节点"""
    for pr in tc.findall(qn("w:tcPr")):
        vm = pr.find(qn("w:vMerge"))
        if vm is not None:
            val = vm.get(qn("w:val"))
            return "restart" if val == "restart" else "continue"
    return None


def split_teacher_place(tail: str) -> tuple[str, str]:
    tail = clean(tail)
    if not tail:
        return "", ""
    parts = tail.split(" ")
    teacher = parts[0]
    if TEACHER_RE.match(teacher):
        return teacher, clean(" ".join(parts[1:]))
    return "", tail


def parse_cell(lines: list[str]) -> list[dict]:
    """一个单元格 → 若干 {name, slots:[{weeks,teacher,place,kind}]}"""
    courses: list[dict] = []
    current: dict | None = None
    for line in lines:
        course_match = COURSE_RE.match(line)
        if course_match:
            current = {"name": clean(course_match.group("name")), "slots": []}
            courses.append(current)
            rest = clean(course_match.group("rest"))
            if rest and WEEKS_RE.match(rest):
                current["slots"].extend(parse_slots(rest))
            continue
        if current is None:
            continue
        if re.search(r"\d\s*周", line):
            current["slots"].extend(parse_slots(line))
    # Word 导出被截断（行尾 "..."）的课程没有时段信息，留一条空周次占位，交给人工补
    for course in courses:
        if not course["slots"]:
            course["slots"].append({"weeks": "", "teacher": "", "place": "", "kind": "", "truncated": True})
    return courses


def parse_slots(text: str) -> list[dict]:
    slots: list[dict] = []
    for chunk in re.split(r"(?<=[）)])\s*(?=\d{1,2}周)|(?<=周)\s+(?=\d{1,2}(?:[-–—~～]\d{1,2})?周)", text):
        match = SLOT_RE.match(chunk.strip())
        if not match:
            continue
        weeks = normalize_weeks(match.group("weeks"))
        if not weeks:
            continue
        teacher, place = split_teacher_place(match.group("tail"))
        slots.append({"weeks": weeks, "teacher": teacher, "place": place, "kind": match.group("kind") or ""})
    return slots


def weekday_of(text: str) -> int:
    match = re.search(r"(?:星期|周)\s*([一二三四五六日天])", clean(text))
    return WEEKDAY_CN[match.group(1)] if match else 0


def table_rows(table) -> list[list]:
    return table._tbl.findall(qn("w:tr"))


def extract(doc: Document) -> tuple[list[dict], dict]:
    records: list[dict] = []
    meta: dict = {}
    for para in doc.paragraphs:
        text = clean(para.text)
        if text and "课表" in text and "title" not in meta:
            meta["title"] = text
        for key, label in (("semester", "学期"), ("major", "专业"), ("clazz", "班级"), ("name", "姓名")):
            if key in meta:
                continue
            match = re.search(rf"{label}\s*[:：]\s*([^\s，,]+)", text)
            if match:
                meta[key] = match.group(1)

    for table in doc.tables:
        trs = table_rows(table)
        if not trs:
            continue
        # 表头行 + 列 → 星期
        header_index, col_weekday = -1, {}
        for ri, tr in enumerate(trs[:5]):
            tcs = tr.findall(qn("w:tc"))
            mapping = {}
            for ci, tc in enumerate(tcs):
                weekday = weekday_of("".join(tc.itertext()))
                if weekday:
                    mapping[ci] = weekday
            if len(mapping) >= 3:
                header_index, col_weekday = ri, mapping
                break
        if header_index < 0:
            continue

        # 行 → 节次
        row_section: dict[int, int] = {}
        for ri, tr in enumerate(trs):
            if ri <= header_index:
                continue
            tcs = tr.findall(qn("w:tc"))
            for tc in tcs[:2]:
                match = SECTION_RE.search("".join(tc.itertext()))
                if match:
                    row_section[ri] = int(match.group(1))
                    break

        # vMerge：restart 起始，后续 continue 归入同一块（列号可能不是连续的 0..n）
        span: dict[tuple[int, int], int] = {}
        active: dict[int, int] = {}
        for ri in range(header_index + 1, len(trs)):
            tcs = trs[ri].findall(qn("w:tc"))
            for ci in col_weekday:
                if ci >= len(tcs):
                    continue
                state = merge_state(tcs[ci])
                if state == "restart":
                    active[ci] = ri
                elif state == "continue" and ci in active:
                    span[(active[ci], ci)] = ri
                elif state is None:
                    active.pop(ci, None)

        for ri in range(header_index + 1, len(trs)):
            tcs = trs[ri].findall(qn("w:tc"))
            start = row_section.get(ri)
            if start is None:
                continue
            for ci, weekday in col_weekday.items():
                if ci >= len(tcs):
                    continue
                lines = cell_lines(tcs[ci])
                if not lines:
                    continue
                if ci in active and active[ci] != ri:
                    continue  # 属于上方 restart 的延续格
                end = row_section.get(span.get((ri, ci), ri), start)
                if end < start:
                    start, end = end, start
                for course in parse_cell(lines):
                    for slot in course["slots"]:
                        if slot.get("truncated"):
                            meta.setdefault("truncated", set()).add(course["name"])
                        records.append({
                            "name": course["name"],
                            "weekday": weekday,
                            "start": start,
                            "end": end,
                            "teacher": slot["teacher"],
                            "place": slot["place"],
                            "weeks": slot["weeks"],
                        })
    return dedupe(records), meta


def dedupe(records: list[dict]) -> list[dict]:
    merged: dict[tuple, dict] = {}
    for record in records:
        key = (record["name"], record["weekday"], record["start"], record["end"], record["teacher"], record["place"])
        if key in merged:
            merged[key]["weeks"] = normalize_weeks("、".join(x for x in (merged[key]["weeks"], record["weeks"]) if x))
        else:
            merged[key] = dict(record)
    return sorted(merged.values(), key=lambda r: (r["weekday"], r["start"], r["name"]))


def row_values(record: dict) -> list:
    """WakeUp 硬规则：地点、老师可以为空，但必须填「无」；周数留空则由人工补"""
    return [
        record["name"],
        record["weekday"],
        record["start"],
        record["end"],
        record["teacher"] or "无",
        record["place"] or "无",
        record["weeks"] or "",
    ]


def write_csv(records: list[dict], path: Path) -> None:
    with path.open("w", encoding="utf-8-sig", newline="") as fh:
        writer = csv.writer(fh, quoting=csv.QUOTE_MINIMAL, lineterminator="\r\n")
        writer.writerow(HEADER)
        for r in records:
            writer.writerow(row_values(r))


def norm_name(name: str) -> str:
    """比对课程名时忽略括号备注和空格：劳动教育与实践（1）→ 劳动教育与实践"""
    return re.sub(r"[（(][^）)]*[）)]|\s", "", name or "")


def load_fill_source(path: Path) -> list[dict]:
    raw = json.loads(path.read_text(encoding="utf-8"))
    courses = raw.get("courses", raw) if isinstance(raw, dict) else raw
    if not isinstance(courses, list):
        raise ValueError("JSON 结构不认识：需要 {courses:[...]} 或数组")
    return [c for c in courses if isinstance(c, dict) and c.get("name")]


def fill_from(records: list[dict], source: list[dict], add_missing: bool = False) -> tuple[int, list[str]]:
    """用网页导出的完整数据回填被 Word 导出器截断的课程"""
    filled, notes = 0, []
    for record in records:
        need_weeks = not record["weeks"]
        need_teacher = not record["teacher"]
        need_place = not record["place"]
        if not (need_weeks or need_teacher or need_place):
            continue
        key = norm_name(record["name"])
        if not key:
            continue
        matches = [c for c in source
                   if (lambda other: other and (other == key or key in other or other in key))(norm_name(c.get("name", "")))]
        if not matches:
            continue
        same_slot = [c for c in matches if c.get("weekday") == record["weekday"] and c.get("start") == record["start"]]
        pool = same_slot or matches
        changed = []
        if need_weeks:
            weeks = normalize_weeks("、".join(str(c.get("weeks") or "") for c in pool))
            if weeks:
                record["weeks"] = weeks
                changed.append(f"周数 {weeks}")
        if need_teacher:
            teacher = next((clean(c.get("teacher") or "") for c in pool if c.get("teacher") and c.get("teacher") != "无"), "")
            if teacher:
                record["teacher"] = teacher
                changed.append(f"老师 {teacher}")
        if need_place:
            place = next((clean(c.get("place") or "") for c in pool if c.get("place") and c.get("place") != "无"), "")
            if place:
                record["place"] = place
                changed.append(f"地点 {place}")
        if changed:
            filled += 1
            notes.append(f"{record['name']} → " + "、".join(changed))

    if add_missing:
        known = {norm_name(r["name"]) for r in records}
        for course in source:
            name_key = norm_name(course.get("name", ""))
            if not name_key or name_key in known or not course.get("weeks"):
                continue
            records.append({
                "name": clean(course["name"]),
                "weekday": int(course.get("weekday") or 0),
                "start": int(course.get("start") or 1),
                "end": int(course.get("end") or course.get("start") or 1),
                "teacher": clean(course.get("teacher") or ""),
                "place": clean(course.get("place") or ""),
                "weeks": normalize_weeks(str(course.get("weeks") or "")),
            })
            known.add(name_key)
            notes.append(f"{course['name']} ← docx 里没有，按网页数据补入")
    return filled, notes


def expand_weeks(weeks: str) -> str:
    """逐周展开备选写法：1-2、4-16 → 1、2、4、5、6…16；6-12双 → 6、8、10、12"""
    if not weeks or weeks == "无":
        return weeks
    numbers: list[int] = []
    for token in weeks.split("、"):
        parity = ""
        if token.endswith("单"):
            parity, token = "单", token[:-1]
        elif token.endswith("双"):
            parity, token = "双", token[:-1]
        match = re.fullmatch(r"(\d{1,2})(?:-(\d{1,2}))?", token.strip())
        if not match:
            continue
        lo = int(match.group(1))
        hi = int(match.group(2) or lo)
        if hi < lo:
            lo, hi = hi, lo
        step = 1 if not parity else 2
        start = lo if not parity else (lo if lo % 2 == (1 if parity == "单" else 0) else lo + 1)
        numbers.extend(range(start, hi + 1, step))
    return "、".join(str(n) for n in sorted(set(numbers))) if numbers else weeks


def write_xlsx(records: list[dict], path: Path, sheet_title: str = "课表") -> None:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = sheet_title
    sheet.append(HEADER)
    for r in records:
        sheet.append(row_values(r))
    for column, width in COLUMN_WIDTHS.items():
        sheet.column_dimensions[column].width = width
    font = Font(name="等线", size=12)
    align = Alignment(vertical="center")
    for row in sheet.iter_rows(min_row=1, max_row=sheet.max_row, max_col=len(HEADER)):
        for cell in row:
            cell.font = font
            cell.alignment = align
            # 周数列锁成文本，否则 Excel 会把 1-16 认成日期
            if cell.column == 7:
                cell.number_format = "@"
    sheet.freeze_panes = "A2"
    workbook.save(path)


def main() -> int:
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except (AttributeError, ValueError):
        pass
    parser = argparse.ArgumentParser(description="教务系统 Word 课表 → 模板 xlsx + WakeUp CSV")
    parser.add_argument("input", help="docx 路径")
    parser.add_argument("-o", "--output", default=None, help="输出前缀，默认与输入同名")
    parser.add_argument("--csv-only", action="store_true", help="只出 csv")
    parser.add_argument("--xlsx-only", action="store_true", help="只出 xlsx")
    parser.add_argument("--weeks-style", choices=["compact", "expanded"], default="compact",
                        help="周数写法：compact=1-2、4-16（官方顿号写法）；expanded=逐周 1、2、4、5…")
    parser.add_argument("--strict", action="store_true",
                        help="剔除周次缺失（导出件被截断）的课程，生成可直接导入的文件")
    parser.add_argument("--set-weeks", action="append", default=[], metavar="名称=周次",
                        help="手工补周次，可重复：--set-weeks \"劳动教育与实践=1-16\"")
    parser.add_argument("--fill-from", metavar="JSON",
                        help="用教务系统网页导出的 jwapp_courses.json 回填被截断的周次/老师/地点")
    parser.add_argument("--add-missing", action="store_true",
                        help="配合 --fill-from：把 docx 里完全没有、网页里有的课程补进来")
    args = parser.parse_args()

    src = Path(args.input)
    if not src.exists():
        print(f"找不到文件：{src}", file=sys.stderr)
        return 2
    if src.suffix.lower() != ".docx":
        print("只认 .docx（.doc 先用 Word 另存为 docx）", file=sys.stderr)
        return 2

    doc = Document(src)
    records, meta = extract(doc)
    if not records:
        print("没解析出课程，检查表格结构", file=sys.stderr)
        return 1

    for patch in args.set_weeks:
        key, _, value = patch.partition("=")
        key, value = key.strip(), value.strip()
        if not key or not value:
            continue
        for record in records:
            if key in record["name"]:
                record["weeks"] = normalize_weeks(value)
                print(f"[补周次] {record['name']} → {record['weeks']}")

    if args.fill_from:
        source_path = Path(args.fill_from)
        if not source_path.exists():
            print(f"找不到回填数据：{source_path}", file=sys.stderr)
            return 2
        try:
            source = load_fill_source(source_path)
        except (json.JSONDecodeError, ValueError) as err:
            print(f"回填数据读不了：{err}", file=sys.stderr)
            return 2
        filled, notes = fill_from(records, source, add_missing=args.add_missing)
        print(f"[回填] {source_path.name} 里 {len(source)} 条课程，补全 {filled} 条")
        for note in notes:
            print(f"  · {note}")

    prefix = Path(args.output) if args.output else src.with_suffix("")
    csv_path = prefix.with_suffix(".csv")
    xlsx_path = prefix.with_suffix(".xlsx")

    # 默认保留全部课程；被导出件截断、缺周次的行周数留空，由人工补齐
    if args.weeks_style == "expanded":
        for record in records:
            if record["weeks"]:
                record["weeks"] = expand_weeks(record["weeks"])
    missing = [r for r in records if not r["weeks"]]
    exportable = [r for r in records if r["weeks"]] if args.strict else records

    if not args.xlsx_only:
        write_csv(exportable, csv_path)
    if not args.csv_only:
        write_xlsx(exportable, xlsx_path, "课表")

    for index, r in enumerate(exportable, start=2):
        flag = "  ← 周数待补" if not r["weeks"] else ""
        print(" | ".join(str(r[k]) for k in ("name", "weekday", "start", "end", "teacher", "place", "weeks")) + flag)
    print(f"\n{len(exportable)} 条上课记录，{len({r['name'] for r in exportable})} 门课")
    if meta.get("title"):
        print(f"来源：{meta['title']}")
    for r in missing:
        line_no = exportable.index(r) + 2
        print(f"[待补] 第 {line_no} 行 {r['name']}（周{r['weekday']} 第{r['start']}-{r['end']} 节）：导出件里这门课"
              f"被截断成「...」，没有周次 —— 补进 CSV 的周数列再导入")
        print(f"       真实周次可从教务系统页面拿：__wakeup.rows().filter(r => r.name.includes('{r['name'][:4]}'))")
    if not args.xlsx_only:
        print(f"CSV  → {csv_path.resolve()}")
    if not args.csv_only:
        print(f"XLSX → {xlsx_path.resolve()}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
