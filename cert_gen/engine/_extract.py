# -*- coding: utf-8 -*-
"""从 .docx 源文件里识别活动信息与名单。

设计原则：宁可少识别、给出 warning，也不要瞎猜出一个错误的正式文件。
所有正则都容忍全角/半角、多余空白，因为真实文件是手打的。
"""
from __future__ import annotations

import datetime
import os
import re

from docx import Document
from docx.oxml.ns import qn
from docx.table import Table
from docx.text.paragraph import Paragraph

from . import CertError
from .model import CertData, Group, Person, GROUP_TITLES
from ._textutil import clean_cell, clean_name

# 模版正文里的默认工作内容（源文件没写时使用）
DEFAULT_WORK_ITEMS = "节目编排、场地布置、物资筹备、现场值守、秩序维护、宣传推送、后勤保障"

_DATE_YMD = r"(\d{4})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日"
_DATE_RANGE = re.compile(
    _DATE_YMD
    + r"\s*(?:至|到|—|–|-|~|～)\s*(?:(\d{4})\s*年\s*)?(?:(\d{1,2})\s*月\s*)?(\d{1,2})\s*日"
)
_DATE_SINGLE = re.compile(_DATE_YMD)
_DATE_NUMERIC_RANGE = re.compile(
    r"(\d{4})[.\-/](\d{1,2})[.\-/](\d{1,2})\s*(?:至|到|—|-|~|～)\s*(?:(\d{4})[.\-/])?(\d{1,2})[.\-/](\d{1,2})"
)

# 分组标题：模版里的三个 + 常见变体
_GROUP_ALIASES = {
    "组织人员": "组织人员",
    "组织者": "组织人员",
    "工作人员": "工作人员",
    "工作成员": "工作人员",
    "参与人员": "参与人员",
    "参加人员": "参与人员",
    "参与学生": "参与人员",
}

_COL_KEYWORDS = {
    "sid": ("学号",),
    "idx": ("序号", "编号"),
    "college": ("学院", "院系", "系别"),
    "major_class": ("专业班级", "专业", "班级"),
    "name": ("姓名", "名字"),
}

# 读取时按文档顺序记录的块
P, TBL = "p", "tbl"


def parse_source(path: str) -> CertData:
    path = os.path.abspath(path)
    if not os.path.isfile(path):
        raise CertError(f"找不到文件：{path}")

    ext = os.path.splitext(path)[1].lower()
    if ext == ".doc":
        raise CertError("不支持旧版 .doc 格式，请先用 Word/WPS「另存为」.docx 再试。")
    if ext in (".txt", ".md"):
        blocks = [(P, line) for line in _read_plain_text(path)]
    elif ext == ".docx":
        blocks = _read_docx(path)
    else:
        raise CertError(f"不支持的文件类型：{ext}，请选择 .docx 文档。")

    data = CertData(source_path=path)
    paragraphs = [b[1] for b in blocks if b[0] == P]
    _fill_from_text(data, paragraphs)
    _fill_groups(data, blocks)
    _post_checks(data, paragraphs)
    return data


# ---------------------------------------------------------------- 读取
def _read_plain_text(path: str) -> list[str]:
    raw = open(path, "rb").read()
    for enc in ("utf-8-sig", "utf-8", "gbk", "utf-16"):
        try:
            return raw.decode(enc).splitlines()
        except UnicodeDecodeError:
            continue
    raise CertError("无法识别文本文件编码，请改为 .docx。")


def _read_docx(path: str) -> list[tuple[str, object]]:
    try:
        doc = Document(path)
    except Exception as exc:  # zipfile.BadZipFile / KeyError / ...
        raise CertError(
            "这个文件不是有效的 Word .docx 文档（可能已损坏，或只是把别的文件改了扩展名）。"
        ) from exc

    blocks: list[tuple[str, object]] = []
    body = doc.element.body
    for child in body.iterchildren():
        if child.tag == qn("w:p"):
            blocks.append((P, Paragraph(child, doc).text))
        elif child.tag == qn("w:tbl"):
            blocks.append((TBL, _table_rows(Table(child, doc))))
    return blocks


def _table_rows(table: Table) -> list[list[str]]:
    rows: list[list[str]] = []
    for row in table.rows:
        rows.append([clean_cell(c.text) for c in row.cells])
    return rows


# ---------------------------------------------------------------- 正文信息
def _fill_from_text(data: CertData, paragraphs: list[str]) -> None:
    flat = re.sub(r"\s+", "", "\n".join(paragraphs))  # 去空白再匹配，规避手打空格

    m = re.search(r"兹有(.{2,40}?)于", flat)
    if m:
        data.club = m.group(1)

    dates = _parse_dates(flat)
    if dates:
        data.start_date, data.end_date = dates

    m = re.search(r"(?:顺利)?开展(?:了|过)?(.{2,100}?)[。\.；;]", flat)
    if m:
        data.activity = m.group(1)

    m = re.search(r"本次活动(?:旨在|的目的是|目的为)(.{2,500}?)[。\.]", flat)
    if not m:
        m = re.search(r"活动目的[：:](.{2,500}?)[。\.]", flat)
    if m:
        data.purpose = m.group(1)

    # 正文点名代表（“张明远、李思远、王浩然等45名同学”）
    m = re.search(r"全过程中，?(.{2,80}?)等(\d{1,3})名同学", flat)
    if not m:
        m = re.search(r"([\u4e00-\u9fa5·]{2,5}(?:、[\u4e00-\u9fa5·]{2,5}){0,4})等(\d{1,3})名同学", flat)
    if m:
        leaders = [x for x in re.split(r"[、,，/]", m.group(1)) if x]
        if 1 <= len(leaders) <= 4 and all(1 < len(x) <= 12 for x in leaders):
            data.leaders = "、".join(leaders)

    m = re.search(r"积极投身(.{2,150}?)等各项工作", flat)
    if m:
        data.work_items = m.group(1)

    # 附件行兜底
    m = re.search(r"附件[：:][“\"']?(.{2,40}?)[”\"']?(.{2,100}?)活动证明名单", flat)
    if m:
        data.club = data.club or m.group(1)
        data.activity = data.activity or m.group(2)

    data.issue_date = _find_issue_date(paragraphs) or data.issue_date


def _parse_dates(flat: str) -> tuple[str, str] | None:
    m = _DATE_RANGE.search(flat)
    if m:
        y1, m1, d1, y2, m2, d2 = m.groups()
        return _iso(y1, m1, d1), _iso(y2 or y1, m2 or m1, d2)
    m = _DATE_NUMERIC_RANGE.search(flat)
    if m:
        y1, m1, d1, y2, m2, d2 = m.groups()
        return _iso(y1, m1, d1), _iso(y2 or y1, m2, d2)
    m = _DATE_SINGLE.search(flat)
    if m:
        y, mo, d = m.groups()
        return _iso(y, mo, d), _iso(y, mo, d)
    return None


def _iso(y: str, m: str, d: str) -> str:
    return f"{int(y):04d}-{int(m):02d}-{int(d):02d}"


def _find_issue_date(paragraphs: list[str]) -> str:
    """落款日期只认落款单位后面紧跟的日期；找不到就默认今天（开具日期）。

    不能拿全文最后一个日期兜底：草稿里往往只有活动日期，
    把它当落款日期会生成一份日期错误的正式文件。
    """
    for i, text in enumerate(paragraphs):
        if "共青团" in text and "委员会" in text:
            for nxt in paragraphs[i + 1: i + 4]:
                m = _DATE_SINGLE.search(re.sub(r"\s+", "", nxt))
                if m:
                    return _iso(*m.groups())
    return datetime.date.today().isoformat()


# ---------------------------------------------------------------- 名单
def _fill_groups(data: CertData, blocks: list[tuple[str, object]]) -> None:
    tables = [b[1] for b in blocks if b[0] == TBL]
    if not tables:
        data.warnings.append("源文件里没有找到名单表格，请手动添加人员。")
        return

    current: str | None = None
    found_heading = False
    grouped: dict[str, list[list[list[str]]]] = {}

    for kind, value in blocks:
        if kind == P:
            title = _group_title(value)
            if title:
                current = title
                found_heading = True
            continue
        grouped.setdefault(current or "参与人员", []).append(value)

    if not found_heading and grouped:
        data.warnings.append(
            "没找到「工作人员/参与人员」这类分组标题，名单已全部归入「参与人员」，请确认。"
        )

    for title, table_list in grouped.items():
        group = Group(title=title)
        for ti, rows in enumerate(table_list):
            _rows_to_people(rows, group, data)
        if group.people:
            data.groups.append(group)

    # 按模版顺序排列
    data.groups.sort(key=lambda g: GROUP_TITLES.index(g.title) if g.title in GROUP_TITLES else 99)

    # 去重
    seen: set[str] = set()
    for group in data.groups:
        unique = []
        for p in group.people:
            key = p.sid.strip() or ("name:" + p.name)
            if key in seen:
                data.warnings.append(f"重复人员已合并：{p.name} {p.sid}".strip())
                continue
            seen.add(key)
            unique.append(p)
        group.people = unique
    data.groups = [g for g in data.groups if g.people]


def _group_title(text: str) -> str | None:
    t = re.sub(r"[\s\u3000:：]+", "", text or "")
    if not t or len(t) > 8:
        return None
    if t in _GROUP_ALIASES:
        return _GROUP_ALIASES[t]
    if t.endswith("人员") and len(t) <= 6:
        return t
    return None



_CAPTION_WORDS = ("名单", "汇总", "合计", "小计", "人员表", "名单表")
_HEADER_WORDS = {"序号", "编号", "学院", "院系", "专业班级", "专业", "班级", "姓名", "名字", "学号", "学生姓名"}


def _is_caption_row(cells: list[str]) -> bool:
    """跳过“XX活动参与人员名单”这类跨列标题行、重复表头行和空行。"""
    filled = [c.strip() for c in cells if c.strip()]
    if not filled:
        return True
    # 跨列合并的标题行：只有一个非空单元格，或所有非空单元格内容相同
    if len(filled) == 1:
        text = filled[0]
        return text in _HEADER_WORDS or any(w in text for w in _CAPTION_WORDS) or len(text) <= 2
    if len(set(filled)) == 1:
        return True
    # 重复出现的表头行
    if all(c in _HEADER_WORDS for c in filled):
        return True
    return False

_SID_RE = re.compile(r"^20\d{8}$")   # 学号：10 位、以 20 开头（排除手机号）


def _looks_like_roster(rows: list[list[str]]) -> bool:
    """没有表头时，判断这张表是否像学生名单：至少 2 个 8~12 位学号。"""
    hits = 0
    for row in rows:
        for cell in row:
            if _SID_RE.match(re.sub(r"\s+", "", cell)):
                hits += 1
                if hits >= 2:
                    return True
    return False


def _rows_to_people(rows: list[list[str]], group: Group, data: CertData) -> None:
    if not rows:
        return
    col = _map_columns(rows[0])
    if col is None:
        if not _looks_like_roster(rows):
            data.warnings.append("跳过了一张不像学生名单的表格（没有姓名/学号表头，也没有学号）。")
            return
        data.warnings.append("有表格没认出表头，已按列位置猜测读取，请核对姓名和学号是否对应。")
        col = _positional_columns(rows)
        body = rows
    else:
        body = rows[1:]

    for cells in body:
        if _is_caption_row(cells):
            continue

        def get(key: str) -> str:
            i = col.get(key, -1)
            return cells[i] if 0 <= i < len(cells) else ""

        person = Person(
            name=clean_name(get("name")),
            college=get("college"),
            major_class=get("major_class"),
            sid=get("sid"),
        )
        if not person.is_empty():
            group.people.append(person)


def _map_columns(header: list[str]) -> dict[str, int] | None:
    col: dict[str, int] = {}
    for i, text in enumerate(header):
        t = re.sub(r"\s+", "", text)
        if not t:
            continue
        for key, words in _COL_KEYWORDS.items():
            if key in col:
                continue
            if any(w in t for w in words):
                col[key] = i
                break
    if "name" not in col and "sid" not in col:
        return None
    return col


def _positional_columns(rows: list[list[str]]) -> dict[str, int]:
    width = max((len(r) for r in rows), default=0)
    if width >= 5:
        return {"idx": 0, "college": 1, "major_class": 2, "name": 3, "sid": 4}
    if width == 4:
        return {"college": 0, "major_class": 1, "name": 2, "sid": 3}
    if width == 3:
        return {"college": 0, "name": 1, "sid": 2}
    if width == 2:
        return {"name": 0, "sid": 1}
    return {"name": 0}


# ---------------------------------------------------------------- 兜底提示
def _post_checks(data: CertData, paragraphs: list[str]) -> None:
    if not any(p.strip() for p in paragraphs):
        data.warnings.append("文档正文是空的。")
    flat_text = re.sub(r"\s+", "", "\n".join(paragraphs))
    m = re.search(r"等(\d{1,3})名同学|(\d{1,3})名同学", flat_text)
    if m and data.total_people():
        said = int(m.group(1) or m.group(2))
        if said != data.total_people():
            data.warnings.append(
                f"正文写的是 {said} 名同学，但名单里识别出 {data.total_people()} 人，请核对表格是否完整。"
            )
    for label, value in (
        ("社团全称", data.club),
        ("活动名称", data.activity),
        ("活动开始/结束日期", data.start_date),
        ("活动目的", data.purpose),
        ("落款日期", data.issue_date),
    ):
        if not value:
            data.warnings.append(f"没有识别到{label}，请在界面上手动填写。")
