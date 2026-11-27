# -*- coding: utf-8 -*-
"""文本清洗与姓名/日期格式化的小工具。"""
from __future__ import annotations

import re

_WS = re.compile(r"[\s\u3000\u00a0]+")


def clean_cell(text: str) -> str:
    """表格单元格文本：去换行/制表符/全角空格，压缩空白。"""
    if not text:
        return ""
    return _WS.sub(" ", text.replace("\u000b", " ")).strip()


def clean_name(text: str) -> str:
    """姓名：去掉所有空白（源文件常用空格对齐，如“陈  晨” → “陈晨”）。"""
    return _WS.sub("", text or "")


def split_names(text: str) -> list[str]:
    return [x for x in re.split(r"[、,，/\s]+", text or "") if x]


def pad_name(name: str) -> str:
    """两字姓名中间补两个空格，与三字姓名对齐（模版“注意”第 4 条）。

    两个半角空格 = 一个汉字宽，正好补足两字姓名缺的那一个字宽；
    用全角空格会宽出两个汉字，反而对不齐。
    """
    n = clean_name(name)
    if len(n) == 2:
        return n[0] + "  " + n[1]
    return n


def join_dates(start: str, end: str) -> str:
    """2026-11-10 ~ 2026-11-24 → 2026年11月10日至11月24日（同年省略第二个年份）。"""
    if not start:
        return ""
    y1, m1, d1 = _split(start)
    if not end or end == start:
        return f"{y1}年{m1}月{d1}日"
    y2, m2, d2 = _split(end)
    if y1 == y2:
        return f"{y1}年{m1}月{d1}日至{m2}月{d2}日"
    return f"{y1}年{m1}月{d1}日至{y2}年{m2}月{d2}日"


def fmt_date(value: str) -> str:
    """2026-11-26 → 2026年11月26日"""
    if not value:
        return ""
    y, m, d = _split(value)
    return f"{y}年{m}月{d}日"


def _split(value: str) -> tuple[int, int, int]:
    parts = re.split(r"[^\d]+", value.strip())
    nums = [int(p) for p in parts if p]
    if len(nums) >= 3:
        return nums[0], nums[1], nums[2]
    raise ValueError(f"日期格式应为 YYYY-MM-DD：{value!r}")
