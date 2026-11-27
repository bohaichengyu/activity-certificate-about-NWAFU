# -*- coding: utf-8 -*-
"""数据模型：一份活动证明所需的全部信息。

这个模块是引擎与界面之间的契约，界面只依赖这里的数据结构。
"""
from __future__ import annotations

from dataclasses import dataclass, field
from typing import List


# 模版中固定的三个名单分组（顺序即模版中的顺序）
GROUP_TITLES = ["组织人员", "工作人员", "参与人员"]


@dataclass
class Person:
    """一条人员记录。所有字段都是纯文本，空串表示未填写。"""

    name: str = ""          # 姓名
    college: str = ""       # 学院
    major_class: str = ""   # 专业班级
    sid: str = ""           # 学号

    def key(self) -> str:
        return (self.sid.strip() or self.name.strip())

    def is_empty(self) -> bool:
        return not (self.name.strip() or self.sid.strip() or self.college.strip())


@dataclass
class Group:
    """一个名单分组，如“工作人员”。"""

    title: str = "参与人员"
    people: List[Person] = field(default_factory=list)


@dataclass
class CertData:
    """一份活动证明的数据。日期统一用 'YYYY-MM-DD' 字符串。"""

    club: str = ""              # 社团全称
    activity: str = ""          # 活动全称
    start_date: str = ""        # 活动开始日期 YYYY-MM-DD
    end_date: str = ""          # 活动结束日期 YYYY-MM-DD
    purpose: str = ""           # 活动目的（一句话，不带句号）
    work_items: str = ""        # 积极投身{work_items}等各项工作
    leaders: str = ""           # 正文点名的代表，如“张明远、李思远、王浩然”，可为空
    groups: List[Group] = field(default_factory=list)
    issue_date: str = ""        # 落款日期 YYYY-MM-DD
    warnings: List[str] = field(default_factory=list)
    source_path: str = ""       # 来源文件，仅用于显示

    # ---------- 便捷属性 ----------
    def total_people(self) -> int:
        return sum(len(g.people) for g in self.groups)

    def group(self, title: str) -> Group | None:
        for g in self.groups:
            if g.title == title:
                return g
        return None

    def ensure_group(self, title: str) -> Group:
        g = self.group(title)
        if g is None:
            g = Group(title=title)
            self.groups.append(g)
        return g
