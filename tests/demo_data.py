# -*- coding: utf-8 -*-
"""演示数据：界面开发与测试用，不依赖任何源文件。"""
from __future__ import annotations

from cert_gen.engine import CertData, Group, Person


def demo_cert() -> CertData:
    staff = Group(
        title="工作人员",
        people=[
            Person(name="张明远", college="动医学院", major_class="动医创卓2401", sid="2026000014"),
            Person(name="李思远", college="机电学院", major_class="机械2604班", sid="2026000017"),
            Person(name="王浩然", college="人文学院", major_class="社会工作2501", sid="2026000018"),
        ],
    )
    participants = Group(
        title="参与人员",
        people=[
            Person(name="陈晨", college="植保学院", major_class="植保2603", sid="2026000016"),
            Person(name="刘宇辰", college="园艺学院", major_class="茶学2501", sid="2026000015"),
            Person(name="赵雪", college="梅西学院", major_class="植保国际2602", sid="2026000019"),
        ],
    )
    return CertData(
        club="计算机技术服务协会",
        activity="人工智能赋能下的人机互动实践",
        start_date="2026-11-10",
        end_date="2026-11-24",
        purpose="通过部署和调试聊天机器人，锻炼同学们运用人工智能开展项目管理与部署的能力，加深对词元等大模型概念的认识，感受人机交互的魅力",
        work_items="节目编排、场地布置、物资筹备、现场值守、秩序维护、宣传推送、后勤保障",
        leaders="张明远、李思远、王浩然",
        groups=[staff, participants],
        issue_date="2026-11-26",
        warnings=[],
        source_path="",
    )


if __name__ == "__main__":
    d = demo_cert()
    print(d.club, d.activity, d.total_people())
