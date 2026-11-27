# -*- coding: utf-8 -*-
"""生成前校验：只报“会生成错误文件”的问题，不追求完备。"""
from __future__ import annotations

import re

from .model import CertData

_DATE_RE = re.compile(r"^\d{4}-\d{2}-\d{2}$")


def validate(data: CertData) -> list[str]:
    problems: list[str] = []

    if not data.club.strip():
        problems.append("缺少「社团全称」。")
    if not data.activity.strip():
        problems.append("缺少「活动名称」。")
    for label, value in (("开始日期", data.start_date), ("结束日期", data.end_date), ("落款日期", data.issue_date)):
        if not value:
            problems.append(f"缺少「{label}」。")
        elif not _DATE_RE.match(value):
            problems.append(f"「{label}」格式应为 YYYY-MM-DD，当前为 {value!r}。")
    if data.start_date and data.end_date and data.start_date > data.end_date:
        problems.append("开始日期晚于结束日期。")
    if not data.purpose.strip():
        problems.append("缺少「活动目的」。")

    people = [p for g in data.groups for p in g.people if not p.is_empty()]
    if not people:
        problems.append("名单为空，至少需要一名人员。")

    seen: dict[str, str] = {}
    dupes: list[str] = []
    for p in people:
        if not p.name.strip():
            problems.append(f"有人员缺少姓名（学号 {p.sid or '未知'}）。")
        if p.sid.strip():
            if p.sid in seen:
                dupes.append(f"{p.name}({p.sid})")
            else:
                seen[p.sid] = p.name
    if dupes:
        problems.append("存在重复学号：" + "、".join(dupes[:5]))

    total = len(people)
    if data.leaders.strip():
        leaders = [x for x in re.split(r"[、,，/]", data.leaders) if x.strip()]
        if len(leaders) > 3:
            problems.append("正文点名的代表最多 3 人，多了会显得不合公文习惯。")
    if total == 0:
        problems.append("名单人数为 0，无法填写「等 N 名同学」。")

    return problems
