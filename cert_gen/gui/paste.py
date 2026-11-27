# -*- coding: utf-8 -*-
"""剪贴板名单解析：把 Excel / WPS 里复制出来的表格识别成人员行。

输入是剪贴板里的纯文本（Excel 复制时用制表符分隔列、换行分隔行），
输出统一为 [学院, 专业班级, 姓名, 学号] 四列，识别不出的位置留空。
"""
from __future__ import annotations

import re
from typing import List, Optional, Sequence

# 学号：6~14 位纯数字
_SID_RE = re.compile(r"^\d{6,14}$")
# 序号：1~3 位纯数字（粘贴时通常带一列序号，需要丢掉）
_INDEX_RE = re.compile(r"^[0-9]{1,3}$")
# 姓名：2~6 个汉字（少数民族姓名可能带间隔号）
_NAME_RE = re.compile(r"^[\u4e00-\u9fa5][\u4e00-\u9fa5·]{1,5}$")
# 学院：以“学院/书院/学系”结尾
_COLLEGE_RE = re.compile(r"(学院|书院|学系|系|研究生院)$")
# 表头文字，整行都是表头时跳过
_HEADERS = {
    "序号", "编号", "学院", "院系", "专业班级", "班级", "专业", "姓名", "名字",
    "学号", "学生姓名", "年级", "备注", "college", "name", "sid", "class",
}
_WS_RE = re.compile(r"[ \u3000]+")


def read_clipboard(widget) -> str:
    """读取剪贴板文本；剪贴板为空或只有图片时返回空串。"""
    try:
        value = widget.clipboard_get()
    except Exception:
        return ""
    return value or ""


def _split_cells(line: str) -> List[str]:
    """把一行拆成单元格：优先制表符，其次逗号，最后连续空格。"""
    if "\t" in line:
        return [c.strip() for c in line.split("\t")]
    if "," in line or "，" in line:
        return [c.strip() for c in re.split(r"[,，]", line)]
    if _WS_RE.search(line):
        return [c.strip() for c in _WS_RE.split(line) if c.strip()]
    return [line.strip()]


def _is_header(cells: Sequence[str]) -> bool:
    if not cells:
        return True
    hits = sum(1 for c in cells if c.strip().lower() in _HEADERS)
    return hits >= max(2, len([c for c in cells if c.strip()]) // 2 + 1)


def _normalize_row(cells: List[str]) -> Optional[List[str]]:
    """把一行若干单元格推断成 [学院, 专业班级, 姓名, 学号]。

    思路：先识别语义明确的列（学号纯数字、学院带“学院”、姓名 2~6 汉字），
    剩下的单元格按出现顺序补进空缺的列；实在认不出就按常见顺序兜底。
    """
    cells = [c.strip() for c in cells]
    while cells and not cells[-1]:
        cells.pop()
    while cells and not cells[0] and len(cells) > 1:
        cells.pop(0)
    if not any(cells):
        return None
    if _is_header(cells):
        return None

    # 去掉最前面的序号列（1~3 位纯数字，且不是唯一的数字列）
    if len(cells) >= 2 and _INDEX_RE.match(cells[0]):
        cells = cells[1:]

    college = major = name = sid = ""
    leftovers: List[str] = []

    # 1) 学号：优先取最长的纯数字
    sid_candidates = [(len(c), i) for i, c in enumerate(cells) if _SID_RE.match(c)]
    if sid_candidates:
        _, pos = max(sid_candidates)
        sid = cells[pos]
        cells = cells[:pos] + cells[pos + 1 :]

    # 2) 学院：优先取以“学院”等结尾的
    for i, c in enumerate(cells):
        if _COLLEGE_RE.search(c):
            college = c
            cells = cells[:i] + cells[i + 1 :]
            break

    # 3) 姓名：取 2~6 个汉字且不是学院名的（优先取靠后的，符合“学院/班级/姓名/学号”习惯顺序）
    for i in range(len(cells) - 1, -1, -1):
        c = cells[i]
        if _NAME_RE.match(c) and not _COLLEGE_RE.search(c):
            name = c
            cells = cells[:i] + cells[i + 1 :]
            break

    # 4) 剩下的是专业班级
    for c in cells:
        if c:
            leftovers.append(c)

    # 5) 兜底：完全是自由文本（如“张三 2026000011”以外的奇怪格式）
    if not sid and leftovers:
        for i, c in enumerate(leftovers):
            if re.search(r"\d{4,}", c):
                sid = c
                leftovers = leftovers[:i] + leftovers[i + 1 :]
                break
    if not name and leftovers:
        name = leftovers.pop(0)
    if not major and leftovers:
        major = leftovers.pop(0)
    if not college and leftovers:
        college = leftovers.pop(0)

    # 6) 若四列都空以外的极端情况：把剩余内容塞进专业班级，避免丢数据
    if leftovers:
        major = (major + " " + " ".join(leftovers)).strip()

    if not (college or major or name or sid):
        return None
    return [college, major, name, sid]


def parse_rows(text: str) -> List[List[str]]:
    """解析剪贴板文本，返回若干 [学院, 专业班级, 姓名, 学号] 行。

    兼容：Excel/WPS 的制表符表格、逗号分隔、空格分隔、单个姓名或学号。
    """
    if not text:
        return []
    rows: List[List[str]] = []
    normalized = text.replace("\r\n", "\n").replace("\r", "\n")
    for raw in normalized.split("\n"):
        if not raw.strip():
            continue
        row = _normalize_row(_split_cells(raw))
        if row is not None:
            rows.append(row)
    return rows


def looks_like_people(text: str) -> bool:
    """粗略判断剪贴板内容像不像名单（至少能解析出一行）。"""
    return bool(parse_rows(text))
