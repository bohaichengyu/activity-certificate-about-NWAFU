# -*- coding: utf-8 -*-
"""按官方模板生成正式「活动证明」。

做法：复制模板 → 定位模板里固定的段落角色 → 重写文字 → 增删表格行 → 删除红色说明段 →
红色字体统一改黑 → 保存。这样页眉校徽、分节、字体、表格宽度等官方格式一个字节都不用重做，
天然和模板一致。

关键格式依据（模板末尾“注意”第 3、4 条）：
- 正文中文 仿宋_GB2312 三号（16pt），西文数字 Times New Roman；
- 表格 仿宋 小四（12pt）；
- 两字姓名中间补两个空格与三字姓名对齐；
- 表格线隐藏（模板已隐藏，这里再兜底一次）；
- 完成后全文不得出现红色字体。
"""
from __future__ import annotations

import copy
import os
import re
import shutil

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor
from docx.table import Table
from docx.text.paragraph import Paragraph

from . import CertError
from ._extract import DEFAULT_WORK_ITEMS
from .model import CertData, GROUP_TITLES
from ._textutil import fmt_date, join_dates, pad_name

BODY_SIZE = 16       # 三号
TITLE_SIZE = 22      # 二号
TABLE_SIZE = 12      # 小四
FONT_ZH = "仿宋_GB2312"
FONT_TITLE = "方正小标宋简体"
FONT_NUM = "Times New Roman"
RED = "FF0000"

# 落款日期前导空格（与模板/样例一致）
_ISSUE_INDENT = " " * 16


def render(data: CertData, out_path: str, template_path: str | None = None) -> str:
    from ._settings import load_settings

    settings = load_settings()
    if settings.get("sort_people") and settings.get("college_order"):
        data = copy.deepcopy(data)
        sort_groups(data, settings["college_order"])

    _check_required(data)

    from ._paths import default_template_path

    tpl = template_path or default_template_path()
    if not os.path.isfile(tpl):
        raise CertError(f"找不到模板文件：{tpl}")

    out_path = _normalize_out(out_path)
    out_dir = os.path.dirname(out_path)
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)
    try:
        shutil.copyfile(tpl, out_path)
    except PermissionError as exc:
        raise CertError(
            f"无法写入输出文件（可能已在 Word/WPS 中打开）：{out_path}\n请先关闭它再生成。"
        ) from exc
    except OSError as exc:
        raise CertError(f"无法写入输出文件：{out_path}\n{exc}") from exc

    try:
        doc = Document(out_path)
        _fill(doc, data)
        doc.save(out_path)
    except CertError:
        raise
    except PermissionError as exc:
        raise CertError(
            f"保存失败：{out_path} 可能正被 Word/WPS 占用，请关闭后重试。"
        ) from exc
    return out_path


# ---------------------------------------------------------------- 排序
def sort_groups(data: CertData, college_order: list[str]) -> None:
    """按官方“注意”第 5 条排序（仅在设置里开启时使用）。

    顺序：学院清单顺序 → 先本科后硕博 → 年级低到高（26 级在前）→ 专业班级。
    """
    order = {str(name).strip(): i for i, name in enumerate(college_order) if str(name).strip()}

    def level(p) -> int:
        text = p.major_class or ""
        return 1 if any(k in text for k in ("硕", "博", "研")) else 0

    def grade(p) -> int:
        m = re.match(r"(\d{4})", p.sid or "")
        return -int(m.group(1)) if m else 0

    def class_no(p) -> int:
        m = re.search(r"(\d+)\s*班?$", p.major_class or "")
        return int(m.group(1)) if m else 0

    for group in data.groups:
        group.people.sort(
            key=lambda p: (
                order.get((p.college or "").strip(), 10_000),
                level(p),
                grade(p),
                p.major_class or "",
                class_no(p),
            )
        )


# ---------------------------------------------------------------- 主流程
def _fill(doc: Document, data: CertData) -> None:
    body = doc.element.body
    paras = _body_paragraphs(body)

    # 注意：正文段里也含 20XX/XXX（活动全称），必须用“整段相等”来定位，
    # 用包含匹配会把角色认错段落。
    p_body = _find_para(paras, lambda t: t.strip().startswith("兹有"))
    p_attach = _find_para(paras, lambda t: t.strip().startswith("附件："))
    p_issue = _find_para(paras, lambda t: re.fullmatch(r"\s*20XX年XX月XX日\s*", t) is not None)
    p_title2 = _find_para(paras, lambda t: t.strip() == "XXX（活动全称）")
    p_note = _find_para(paras, lambda t: t.strip().rstrip("：:") == "注意")
    p_note_end = _find_para(paras, lambda t: t.strip().startswith("9."))

    if p_body is None or p_attach is None or p_issue is None:
        raise CertError("模板结构异常：没有找到正文/附件/落款日期段落，请确认模板文件没有被改动。")

    # 1) 正文
    _rewrite(Paragraph(p_body, doc), _body_text(data), BODY_SIZE, FONT_ZH, FONT_NUM)
    # 2) 附件行
    _rewrite(
        Paragraph(p_attach, doc),
        f"附件：“{data.club}”{data.activity}活动证明名单",
        BODY_SIZE, FONT_ZH, FONT_NUM,
    )
    # 3) 落款日期
    _rewrite(
        Paragraph(p_issue, doc),
        _ISSUE_INDENT + fmt_date(data.issue_date),
        BODY_SIZE, FONT_ZH, FONT_NUM,
    )
    # 4) 第二页标题 = 活动全称
    if p_title2 is not None:
        _rewrite(Paragraph(p_title2, doc), data.activity, TITLE_SIZE, FONT_TITLE, FONT_TITLE)

    # 5) 分组：填标题、删掉没人的分组
    _apply_groups(doc, data)

    # 6) 删除模板末尾的红色“注意”说明段
    if p_note is not None:
        _remove_range(body, p_note, p_note_end if p_note_end is not None else p_note)

    # 7) 红色字体全部改黑
    _kill_red(doc)

    # 8) 正文西文/数字统一 Times New Roman（模板里“特此证明。”等静态段
    #    的 ascii 仍是仿宋，按官方要求第 3 条统一掉）
    _normalize_body_ascii(doc)

    # 9) 空段对齐人工样例：附件行→落款、落款→第二页之间各只留一个空段
    #    （模板里多出来的空行会把落款往下顶，可能挤到第二页）
    _normalize_spacing(body, doc, p_attach, p_issue)

    # 10) 删掉模板末尾说明段后留下的多余空段，避免文末多出半页空白
    _trim_trailing_blanks(body)


# ---------------------------------------------------------------- 分组与表格
def _apply_groups(doc: Document, data: CertData) -> None:
    body = doc.element.body
    paras = _body_paragraphs(body)
    headings = _group_headings(paras)

    counter = 0
    for title in GROUP_TITLES:
        head = headings.get(title)
        if head is None:
            continue
        group = data.group(title)
        if not group or not group.people:
            _remove_group(body, head)
            continue
        _set_para_text(Paragraph(head, doc), title)
        tbl_el = _next_table(body, head)
        if tbl_el is None:
            continue
        _fill_table(doc, tbl_el, group.people, counter)
        counter += len(group.people)

    # 模板里没有、但数据里有的自定义分组：追加到最后一组后面（通常不会发生）
    extras = [g for g in data.groups if g.title not in GROUP_TITLES and g.people]
    if extras:
        last_tbl = None
        for title in reversed(GROUP_TITLES):
            h = headings.get(title)
            if h is not None:
                last_tbl = _next_table(body, h)
                break
        for g in extras:
            if last_tbl is None:
                continue
            new_el = copy.deepcopy(last_tbl)
            last_tbl.addnext(new_el)
            _fill_table(doc, new_el, g.people, counter)
            counter += len(g.people)
            last_tbl = new_el


def _fill_table(doc: Document, tbl_el, people, start_index: int) -> None:
    tbl = Table(tbl_el, doc)
    trs = tbl_el.findall(qn("w:tr"))
    if not trs:
        return
    proto = copy.deepcopy(trs[-1] if len(trs) > 1 else trs[0])
    for tr in trs[1:]:
        tbl_el.remove(tr)
    for _ in people:
        new_tr = copy.deepcopy(proto)
        # 复制出来的行会带上相同的 w14:paraId / w14:textId，
        # Word 打开时可能提示“发现无法读取的内容”，这里全部去掉。
        for node in new_tr.iter():
            for attr in list(node.attrib):
                if attr.endswith("}paraId") or attr.endswith("}textId"):
                    del node.attrib[attr]
        tbl_el.append(new_tr)

    tbl = Table(tbl_el, doc)
    for i, person in enumerate(people):
        row = tbl.rows[i + 1]  # 第 0 行是表头，保持不变
        _set_cell(row.cells[0], str(start_index + i + 1), ascii_font=FONT_NUM)
        _set_cell(row.cells[1], person.college)
        _set_cell(row.cells[2], person.major_class)
        name = pad_name(person.name)
        size = _name_size(len(name.replace("\u3000", "")))
        _set_cell(row.cells[3], name, size=size)
        _set_cell(row.cells[4], person.sid)


def _name_size(length: int) -> int:
    """四字/少数民族姓名适当缩小字号，保证一行放得下（模板“注意”第 4 条）。"""
    if length <= 4:
        return TABLE_SIZE
    if length == 5:
        return 10.5
    if length <= 7:
        return 9
    return 8


def _set_cell(cell, text: str, size: float = TABLE_SIZE, ascii_font: str = FONT_ZH) -> None:
    paras = cell.paragraphs
    first = paras[0]
    for extra in paras[1:]:
        extra._element.getparent().remove(extra._element)
    for run in list(first.runs):
        run._element.getparent().remove(run._element)
    run = first.add_run(text)
    _style_run(run, size, FONT_ZH, ascii_font)
    first.alignment = WD_ALIGN_PARAGRAPH.CENTER


def _remove_group(body, head) -> None:
    tbl = _next_table(body, head)
    following = _next_element(body, head)
    if tbl is not None:
        after = _next_element(body, tbl)
        body.remove(tbl)
        if after is not None and _is_empty_para(after):
            body.remove(after)
    elif following is not None and _is_empty_para(following):
        body.remove(following)
    body.remove(head)


# ---------------------------------------------------------------- 文本装配
def _body_text(data: CertData) -> str:
    n = data.total_people()
    leaders = data.leaders.strip()
    work = data.work_items.strip() or DEFAULT_WORK_ITEMS
    purpose = data.purpose.strip().rstrip("。.")
    period = join_dates(data.start_date, data.end_date)

    lead_part = f"{leaders}等{n}名同学" if leaders else f"{n}名同学"
    return (
        f"兹有{data.club}于{period}顺利开展{data.activity}。"
        f"本次活动旨在{purpose}。"
        "在本次活动的前期筹备、现场开展及后期收尾全过程中，"
        f"{lead_part}积极主动、勇于担当、认真履职、倾力奉献，"
        f"积极投身{work}等各项工作，高效完成各项任务，全力保障本次{data.activity}"
        "有序、平稳、圆满落幕，充分彰显了我校学生良好的综合素质与责任担当。"
    )


def _rewrite(para: Paragraph, text: str, size: float, eastasia: str, ascii_font: str,
             bold: bool = False) -> None:
    para.clear()
    run = para.add_run(text)
    _style_run(run, size, eastasia, ascii_font, bold=bold)


def _style_run(run, size: float, eastasia: str, ascii_font: str, bold: bool | None = None) -> None:
    run.font.size = Pt(size)
    run.font.name = ascii_font
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.get_or_add_rFonts()
    rfonts.set(qn("w:eastAsia"), eastasia)
    rfonts.set(qn("w:ascii"), ascii_font)
    rfonts.set(qn("w:hAnsi"), ascii_font)
    rfonts.set(qn("w:cs"), ascii_font)
    if bold is not None:
        run.font.bold = bold
    run.font.color.rgb = RGBColor(0, 0, 0)


def _set_para_text(para: Paragraph, text: str) -> None:
    """只改文字，保留模板原有的字体/字号（用于分组小标题）。"""
    runs = para.runs
    if runs:
        runs[0].text = text
        for extra in runs[1:]:
            extra._element.getparent().remove(extra._element)
    else:
        para.add_run(text)


# ---------------------------------------------------------------- 红色字体
def _normalize_body_ascii(doc: Document) -> None:
    """把正文段落里 仿宋_GB2312 的 run 的 ascii 字体改成 Times New Roman。

    只动 eastAsia=仿宋_GB2312 的正文 run，标题（方正小标宋）、
    “附件”标签（黑体）、分组小标题（方正仿宋）保持原样。
    表格单元格另行处理（沿用官方样例：仅序号列用 Times New Roman）。
    """
    for para in doc.paragraphs:
        for run in para.runs:
            rpr = run._element.rPr
            if rpr is None or rpr.rFonts is None:
                continue
            if rpr.rFonts.get(qn("w:eastAsia")) != FONT_ZH:
                continue
            for attr in ("w:ascii", "w:hAnsi", "w:cs"):
                rpr.rFonts.set(qn(attr), FONT_NUM)


def _kill_red(doc: Document) -> None:
    parts = [doc.element.body]
    for section in doc.sections:
        for holder in (
            section.header, section.footer,
            section.first_page_header, section.first_page_footer,
            section.even_page_header, section.even_page_footer,
        ):
            try:
                parts.append(holder._element)
            except Exception:
                continue
    for part in parts:
        for color in part.xpath(".//w:color"):
            val = (color.get(qn("w:val")) or "").upper()
            if val in (RED, "FF0000", "F00"):
                color.set(qn("w:val"), "000000")


# ---------------------------------------------------------------- 工具
def _body_paragraphs(body) -> list:
    return [el for el in body.iterchildren() if el.tag == qn("w:p")]


def _para_text(el) -> str:
    return "".join(el.xpath(".//w:t/text()"))


def _find_para(paras, predicate):
    for el in paras:
        if predicate(_para_text(el)):
            return el
    return None


def _group_headings(paras) -> dict:
    found = {}
    for el in paras:
        text = _para_text(el).strip()
        if text in GROUP_TITLES:
            found.setdefault(text, el)
    return found


def _next_element(body, el):
    nxt = el.getnext()
    return nxt


def _next_table(body, el):
    nxt = el.getnext()
    while nxt is not None and nxt.tag != qn("w:tbl"):
        if nxt.tag == qn("w:p") and _para_text(nxt).strip():
            return None  # 中间隔了正文，说明没有对应的表
        nxt = nxt.getnext()
    return nxt


def _is_empty_para(el) -> bool:
    return el is not None and el.tag == qn("w:p") and not _para_text(el).strip()


def _has_section_break(el) -> bool:
    return bool(el.xpath(".//w:sectPr"))


def _normalize_spacing(body, doc: Document, p_attach, p_issue) -> None:
    """把模板里多余的空段收敛成一个，与人工做出来的正式文件保持一致。

    模板原始顺序（正文页）：
        附件：“…”活动证明名单
        （空）（空）                 ← 人工样例只留 1 个
        共青团…委员会
        20XX年XX月XX日
        （空）（空）（含分节符的空段）  ← 人工样例只留“分节符”那一个
        附件
    """
    p_commit = _find_para(_body_paragraphs(body), lambda t: "共青团" in t and "委员会" in t)
    p_label = _find_para(_body_paragraphs(body), lambda t: t.strip() == "附件")
    if p_attach is not None and p_commit is not None:
        _keep_one_blank(body, p_attach, p_commit)
    if p_issue is not None and p_label is not None:
        _keep_one_blank(body, p_issue, p_label)


def _keep_one_blank(body, start_el, end_el) -> None:
    """删除 start 与 end 之间的空段，只保留 1 个（优先保留含分节符的那个）。"""
    between = []
    el = start_el.getnext()
    while el is not None and el is not end_el:
        between.append(el)
        el = el.getnext()
    empties = [e for e in between if _is_empty_para(e)]
    if len(empties) <= 1:
        return
    sect = [e for e in empties if _has_section_break(e)]
    keep = sect[0] if sect else empties[0]
    for e in empties:
        if e is not keep:
            body.remove(e)


def _trim_trailing_blanks(body) -> None:
    """只保留文末一个空段（与正常公文一致），并避开含分节符的段落。"""
    kept_empty = 0
    for el in reversed([e for e in body.iterchildren() if e.tag in (qn("w:p"), qn("w:tbl"))]):
        if el.tag == qn("w:p") and _is_empty_para(el) and not _has_section_break(el):
            if kept_empty >= 1:
                body.remove(el)
            else:
                kept_empty += 1
        else:
            break


def _remove_range(body, start, end) -> None:
    if start is None:
        return
    el = start
    while el is not None:
        nxt = el.getnext()
        body.remove(el)
        if el is end:
            break
        el = nxt


# ---------------------------------------------------------------- 校验/路径
def _check_required(data: CertData) -> None:
    missing = []
    for label, value in (
        ("社团全称", data.club),
        ("活动名称", data.activity),
        ("活动开始日期", data.start_date),
        ("活动结束日期", data.end_date),
        ("活动目的", data.purpose),
        ("落款日期", data.issue_date),
    ):
        if not (value or "").strip():
            missing.append(label)
    if data.total_people() == 0:
        missing.append("人员名单")
    if missing:
        raise CertError("生成前还缺少：" + "、".join(missing) + "。请在界面上补全后再生成。")
    # 日期格式提前校验，避免写到一半才报错
    for label, value in (("开始日期", data.start_date), ("结束日期", data.end_date),
                         ("落款日期", data.issue_date)):
        try:
            fmt_date(value)
        except ValueError as exc:
            raise CertError(f"「{label}」格式不正确：{value}（应为 YYYY-MM-DD）") from exc


def _normalize_out(out_path: str) -> str:
    path = os.path.abspath(out_path)
    if not path.lower().endswith(".docx"):
        path += ".docx"
    return path
